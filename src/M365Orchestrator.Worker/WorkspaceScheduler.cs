using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.Extensions.Configuration;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;

namespace M365Orchestrator.Worker;

internal sealed class WorkspaceScheduler(IServiceScopeFactory scopes, ILogger<WorkspaceScheduler> logger,
    IDataProtectionProvider protection, IConfiguration configuration) : BackgroundService
{
    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        using var timer = new PeriodicTimer(TimeSpan.FromMinutes(5));
        do
        {
            try { await ScheduleAsync(stoppingToken); }
            catch (OperationCanceledException) when (stoppingToken.IsCancellationRequested) { return; }
            catch (Exception ex) { logger.LogWarning("Workspace scheduling failed ({ErrorType})", ex.GetType().Name); }
        } while (await timer.WaitForNextTickAsync(stoppingToken));
    }

    private async Task ScheduleAsync(CancellationToken ct)
    {
        await using var scope = scopes.CreateAsyncScope();
        var db = scope.ServiceProvider.GetRequiredService<OrchestratorDb>();
        var store = scope.ServiceProvider.GetRequiredService<OrchestratorStore>();
        var workloads = scope.ServiceProvider.GetRequiredService<WorkloadRegistry>();
        await RuntimeSettings.RestoreAsync(db, protection, configuration, ct);
        await using var tx = await db.Database.BeginTransactionAsync(ct);
        var locked = await db.Database.SqlQueryRaw<bool>("SELECT pg_try_advisory_xact_lock(48676081) AS \"Value\"")
            .SingleAsync(ct);
        if (!locked)
            return;

        var now = DateTimeOffset.UtcNow;
        var day = now - TimeSpan.FromHours(24);
        if (configuration.GetValue<bool>("DEMO_MODE"))
            await CleanupExpiredDemoTenantsAsync(db, now, ct);
        await GovernanceSweepAsync(db, store, workloads, now, ct);
        var candidates = await db.Manifests.Where(m => m.ApprovalStatus == "approved"
            && db.Tenants.Any(t => t.Id == m.TenantId && t.ConsentStatus == "active")
            && (m.ReviewDueAt <= now && m.LifecycleState != "archived" && m.LifecycleState != "read_only"
                && m.LifecycleState != "no_access"
            || !db.Jobs.Any(j => j.WorkspaceManifestId == m.Id && j.JobType == JobTypes.Drift
                && (j.CreatedAt > day || j.Status == "running" || j.Status == "queued" || j.Status == "failed_retriable"))))
            .OrderBy(m => m.Id).ToListAsync(ct);
        foreach (var manifest in candidates)
        {
            if (manifest.ReviewDueAt <= now && manifest.LifecycleState != "archived" && manifest.LifecycleState != "read_only"
                && manifest.LifecycleState != "no_access"
                && (Archive(manifest, now) || AutoLock(manifest, now)))
            {
                var job = store.Enqueue(manifest.TenantId, JobTypes.Reconcile, manifest.Id,
                    payload: new ManifestJobInput(manifest.DesiredHash), workloadType: manifest.WorkloadType);
                store.Audit(job, manifest.LifecycleState == "archived" ? "lifecycle_expired" : "lifecycle_overdue",
                    "lock", manifest.TargetResourceUri);
                continue;
            }
            if (!await db.Jobs.AnyAsync(j => j.WorkspaceManifestId == manifest.Id && j.JobType == JobTypes.Drift
                && (j.CreatedAt > day || j.Status == "running" || j.Status == "queued" || j.Status == "failed_retriable"), ct))
                store.Enqueue(manifest.TenantId, JobTypes.Drift, manifest.Id, "plan",
                    new ManifestJobInput(manifest.DesiredHash), manifest.WorkloadType);
        }
        await db.SaveChangesAsync(ct);
        await tx.CommitAsync(ct);
    }

    private static async Task CleanupExpiredDemoTenantsAsync(OrchestratorDb db, DateTimeOffset now,
        CancellationToken ct)
    {
        var expired = await db.Tenants.Where(t => t.IsDemoTenant && t.ExpiresAt <= now
            && t.ConsentStatus != "suspended").ToListAsync(ct);
        if (expired.Count == 0) return;
        var tenantIds = expired.Select(t => t.Id).ToArray();
        var manifests = await db.Manifests.Where(m => tenantIds.Contains(m.TenantId)).ToListAsync(ct);
        var manifestIds = manifests.Select(m => m.Id).ToArray();
        var jobs = await db.Jobs.Where(j => j.WorkspaceManifestId != null
            && manifestIds.Contains(j.WorkspaceManifestId.Value)).ToListAsync(ct);
        var auditLogs = await db.AuditLogs.Where(a => a.WorkspaceManifestId != null
            && manifestIds.Contains(a.WorkspaceManifestId.Value)).ToListAsync(ct);
        db.Jobs.RemoveRange(jobs);
        db.AuditLogs.RemoveRange(auditLogs);
        db.Manifests.RemoveRange(manifests);
        foreach (var tenant in expired)
        {
            tenant.ConsentStatus = "suspended";
            tenant.UpdatedAt = now;
        }
    }

    private static async Task GovernanceSweepAsync(OrchestratorDb db, OrchestratorStore store,
        WorkloadRegistry workloads, DateTimeOffset now, CancellationToken ct)
    {
        var lastRunJson = await db.SystemSettings.AsNoTracking().Where(s => s.Key == "governance_last_sweep")
            .Select(s => s.ValueJson).SingleOrDefaultAsync(ct);
        var lastRun = lastRunJson is null ? DateTimeOffset.MinValue
            : JsonSerializer.Deserialize<DateTimeOffset>(lastRunJson);
        if (now - lastRun < TimeSpan.FromDays(1))
            return;

        var manifests = await db.Manifests.Where(m => m.ApprovalStatus == "approved" && m.ReviewDueAt != null
            && db.Tenants.Any(t => t.Id == m.TenantId && t.ConsentStatus == "active"))
            .ToListAsync(ct);
        foreach (var manifest in manifests)
        {
            var remaining = manifest.ReviewDueAt!.Value - now;
            var status = remaining < TimeSpan.Zero ? "overdue"
                : remaining <= TimeSpan.FromDays(30) ? "due_soon" : "valid";
            using (var ownerSpec = JsonDocument.Parse(manifest.ManifestJson))
            {
                if (ownerSpec.RootElement.TryGetProperty("accessControl", out var access)
                    && access.TryGetProperty("enforceMinimumOwners", out var enforce)
                    && enforce.ValueKind == JsonValueKind.True
                    && access.TryGetProperty("minimumOwners", out var minimum)
                    && minimum.TryGetInt32(out var required)
                    && access.TryGetProperty("owners", out var ownerList)
                    && ownerList.ValueKind == JsonValueKind.Array)
                {
                    var owners = ownerList.EnumerateArray().Select(owner =>
                        owner.TryGetProperty("upnOrEntraId", out var identity) && identity.ValueKind == JsonValueKind.String
                            ? identity.GetString() : null).Where(identity => !string.IsNullOrWhiteSpace(identity))
                        .Select(identity => identity!).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
                    if (workloads.Get(manifest.WorkloadType) is M365Orchestrator.Workloads.SharePoint.SharePointWorkloadProvider provider)
                    {
                        var tenant = await db.Tenants.SingleAsync(t => t.Id == manifest.TenantId, ct);
                        var health = await provider.CheckOwnerHealthAsync(tenant.ToContext(), owners, ct);
                        if (health.ActiveOwnerCount < required)
                            status = "orphaned_owner";
                    }
                }
            }
            if (status == manifest.AttestationStatus)
                continue;
            manifest.AttestationStatus = status;
            manifest.UpdatedAt = now;
            if (status is not ("due_soon" or "overdue" or "orphaned_owner"))
                continue;
            try
            {
                using var spec = JsonDocument.Parse(manifest.ManifestJson);
                if (!spec.RootElement.TryGetProperty("notifications", out var notifications)
                    || !notifications.TryGetProperty("webhookUrl", out var url)
                    || url.ValueKind != JsonValueKind.String || string.IsNullOrWhiteSpace(url.GetString()))
                    continue;
                var job = store.Enqueue(manifest.TenantId, "NOTIFY_WEBHOOK", manifest.Id,
                    payload: new { Url = url.GetString(), Event = status switch
                        {
                            "due_soon" => "attestation_reminder",
                            "overdue" => "attestation_overdue",
                            _ => "orphaned_owner"
                        },
                        SourceJobId = Guid.NewGuid(), SiteUrl = manifest.TargetResourceUri }, workloadType: manifest.WorkloadType);
                store.Audit(job, "owner_attestation_notification", "create", manifest.TargetResourceUri);
            }
            catch (JsonException) { }
        }
        await RuntimeSettings.PutAsync(db, "governance_last_sweep", now.ToString("O"), false,
            "system_worker", ct);
    }

    private static bool Archive(WorkspaceManifest manifest, DateTimeOffset now)
    {
        var spec = JsonNode.Parse(manifest.ManifestJson)!.AsObject();
        if (spec["lifecycle"] is not JsonObject lifecycle || lifecycle["archiveOnExpiry"]?.GetValue<bool>() != true)
            return false;
        if (lifecycle["lockState"]?.GetValue<string>() != "NoAccess")
            lifecycle["lockState"] = "ReadOnly";
        manifest.LifecycleState = "archived";
        manifest.ManifestJson = spec.ToJsonString();
        manifest.DesiredHash = ManifestIdentity.Hash(JsonSerializer.SerializeToElement(spec));
        manifest.LastDriftStatus = "unknown";
        manifest.UpdatedAt = now;
        return true;
    }

    private static bool AutoLock(WorkspaceManifest manifest, DateTimeOffset now)
    {
        if (manifest.ReviewDueAt is not { } dueAt || now < dueAt)
            return false;
        var spec = JsonNode.Parse(manifest.ManifestJson)!.AsObject();
        if (spec["lifecycle"] is not JsonObject lifecycle)
            return false;
        var days = lifecycle["autoLockOnOverdueDays"]?.GetValue<int>() ?? 0;
        if (days <= 0)
            return false;
        if (now < dueAt.AddDays(days))
            return false;
        if (lifecycle["lockState"]?.GetValue<string>() == "NoAccess")
            manifest.LifecycleState = "no_access";
        else
        {
            lifecycle["lockState"] = "ReadOnly";
            manifest.LifecycleState = "read_only";
        }
        manifest.ManifestJson = spec.ToJsonString();
        manifest.DesiredHash = ManifestIdentity.Hash(JsonSerializer.SerializeToElement(spec));
        manifest.LastDriftStatus = "unknown";
        manifest.UpdatedAt = now;
        return true;
    }
}
