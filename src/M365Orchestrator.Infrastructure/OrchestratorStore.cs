using System.Text.Json;
using Microsoft.Extensions.Configuration;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Storage;
using M365Orchestrator.Domain;

namespace M365Orchestrator.Infrastructure;

public sealed class OrchestratorStore(OrchestratorDb db, IConfiguration? configuration = null)
{
    public async Task<Guid> EnrollTenantAsync(Guid entraTenantId, CancellationToken ct, Guid? actorObjectId = null)
    {
        await using var tx = db.Database.CurrentTransaction is null ? await db.Database.BeginTransactionAsync(ct) : null;
        await db.Database.ExecuteSqlInterpolatedAsync($"""
            INSERT INTO tenants (entra_tenant_id, tenant_name, default_domain, spo_root_url, spo_admin_url, last_consent_at)
            VALUES ({entraTenantId}, '', '', '', '', now())
            ON CONFLICT (entra_tenant_id) DO UPDATE
              SET last_consent_at = now(), updated_at = now(),
                  consent_status = CASE WHEN tenants.consent_status = 'suspended' THEN 'suspended' ELSE 'pending_consent' END;
            """, ct);
        var tenant = await db.Tenants.SingleAsync(t => t.EntraTenantId == entraTenantId, ct);
        if (configuration?.GetValue<bool>("DEMO_MODE") == true)
        {
            tenant.IsDemoTenant = true;
            tenant.ExpiresAt ??= DateTimeOffset.UtcNow.AddHours(Math.Clamp(
                configuration.GetValue<int?>("DEMO_TTL_HOURS") ?? 24, 1, 720));
        }
        if (tenant.ConsentStatus != "suspended")
            Enqueue(tenant.Id, JobTypes.Onboard);
        db.AuditLogs.Add(new() { TenantId = tenant.Id, ActorType = "customer_admin", ActorId = actorObjectId?.ToString("D"),
            Step = "tenant_consent", Action = "update" });
        await db.SaveChangesAsync(ct);
        if (tx is not null)
            await tx.CommitAsync(ct);
        return tenant.Id;
    }

    public Job Enqueue(Guid tenantId, string type, Guid? manifestId = null, string mode = "apply",
        object? payload = null, string workloadType = "sharepoint")
    {
        var job = new Job
        {
            TenantId = tenantId, JobType = type, WorkspaceManifestId = manifestId, Mode = mode,
            PayloadJson = JsonSerializer.Serialize(payload ?? new { }), WorkloadType = workloadType,
            RunAfter = DateTimeOffset.UtcNow.AddSeconds(-5)
        };
        db.Jobs.Add(job);
        return job;
    }

    public async Task<Job?> ClaimAsync(string worker, CancellationToken ct)
    {
        await using var tx = await db.Database.BeginTransactionAsync(ct);
        await db.Database.ExecuteSqlRawAsync("""
            WITH exhausted AS (
                SELECT id FROM jobs
                 WHERE status = 'running' AND lease_expires_at < now() AND attempts >= max_attempts
                 FOR UPDATE SKIP LOCKED
            ), expired AS (
                UPDATE jobs SET status = 'dead_letter', last_error = 'Worker lease expired',
                    locked_by = NULL, lease_token = NULL, lease_expires_at = NULL, updated_at = now()
                WHERE id IN (SELECT id FROM exhausted)
                RETURNING id, tenant_id, workspace_manifest_id, workload_type
            )
            INSERT INTO audit_logs (job_id, tenant_id, workspace_manifest_id, workload_type, actor_type, step, action)
            SELECT id, tenant_id, workspace_manifest_id, workload_type, 'system_worker', 'dead_letter', 'error'
              FROM expired
            """, ct);
        var job = (await db.Jobs.FromSqlInterpolated($"""
            UPDATE jobs SET status = 'running', locked_by = {worker}, lease_token = {Guid.NewGuid()},
                lease_expires_at = now() + interval '3 minutes', attempts = attempts + 1, updated_at = now()
            WHERE id = (
                SELECT id FROM jobs
                  WHERE attempts < max_attempts AND (
                     (status IN ('queued', 'failed_retriable') AND run_after <= now())
                      OR (status = 'running' AND lease_expires_at < now())
                  )
                  ORDER BY run_after, created_at, id FOR UPDATE SKIP LOCKED LIMIT 1
            )
            RETURNING *
            """).AsNoTracking().ToListAsync(ct)).SingleOrDefault();
        if (job is not null)
        {
            Audit(job, "running", "update");
            await db.SaveChangesAsync(ct);
        }
        await tx.CommitAsync(ct);
        return job;
    }

    public Task<int> HeartbeatAsync(Job job, CancellationToken ct) =>
        db.Database.ExecuteSqlInterpolatedAsync($"""
            UPDATE jobs SET lease_expires_at = now() + interval '3 minutes'
             WHERE id = {job.Id} AND lease_token = {job.LeaseToken} AND lease_expires_at > now()
            """, ct);

    public async Task<bool> CompleteAsync(Job job, string status, string? error, TimeSpan delay,
        object? result, CancellationToken ct, bool countAttempt = true)
    {
        var resultJson = result is null ? null : JsonSerializer.Serialize(result);
        await using var tx = await db.Database.BeginTransactionAsync(ct);
        var changed = await db.Database.ExecuteSqlInterpolatedAsync($"""
            UPDATE jobs SET status = {status}, last_error = {error}, run_after = now() + {delay},
                result_json = CAST({resultJson} AS jsonb), updated_at = now(),
                attempts = attempts - { (countAttempt ? 0 : 1) },
                locked_by = NULL, lease_expires_at = NULL, lease_token = NULL
             WHERE id = {job.Id} AND lease_token = {job.LeaseToken} AND lease_expires_at > now()
            """, ct);
        if (changed == 0)
            return false;
        Audit(job, status, error is null ? "update" : "error",
            diff: error is null ? null : JsonSerializer.Serialize(new { error }));
        await db.SaveChangesAsync(ct);
        await tx.CommitAsync(ct);
        return true;
    }

    public void Audit(Job job, string step, string action, string? target = null, string? diff = null,
        string? requestId = null) => db.AuditLogs.Add(new()
    {
        JobId = job.Id, TenantId = job.TenantId, WorkspaceManifestId = job.WorkspaceManifestId,
        WorkloadType = job.WorkloadType, ActorType = "system_worker", Step = step, Action = action,
        TargetRef = target, DiffJson = diff ?? "{}", SpRequestGuid = requestId
    });
}
