using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Web.Auth;

namespace M365Orchestrator.Web;

internal static class OwnerHomeApi
{
    public static void MapOwnerHomeApi(this WebApplication app)
    {
        app.MapGet("/api/v1/owner-home", async (PortalScope scope, CancellationToken ct) =>
        {
            // The route is Owner-only; mark the shared scope accordingly before using its tenant-filtered queries.
            scope.IsOperator = true;
            var now = DateTimeOffset.UtcNow;
            var since = now.AddDays(-7);
            var reviewUntil = now.AddDays(30);
            var tenants = await scope.Tenants.AsNoTracking().OrderBy(t => t.TenantName).Select(t => new
            {
                tenantId = t.Id,
                tenantName = t.TenantName,
                defaultDomain = t.DefaultDomain,
                consentStatus = t.ConsentStatus,
                lastHealthCheckAt = t.LastHealthCheckAt,
                lastError = t.LastError,
                workspaceCount = scope.Manifests.AsNoTracking().Count(m => m.TenantId == t.Id),
                pendingApprovalCount = scope.Manifests.AsNoTracking().Count(m => m.TenantId == t.Id && m.ApprovalStatus == "pending_approval"),
                driftedCount = scope.Manifests.AsNoTracking().Count(m => m.TenantId == t.Id && m.LastDriftStatus == "drifted"),
                overdueAttestationCount = scope.Manifests.AsNoTracking().Count(m => m.TenantId == t.Id && m.AttestationStatus == "overdue"),
                reviewsDueNext30DaysCount = scope.Manifests.AsNoTracking().Count(m => m.TenantId == t.Id
                    && m.ReviewDueAt >= now && m.ReviewDueAt <= reviewUntil),
                activeJobCount = scope.Jobs.AsNoTracking().Count(j => j.TenantId == t.Id && (j.Status == "queued" || j.Status == "running")),
                failedJobCountLast7Days = scope.Jobs.AsNoTracking().Count(j => j.TenantId == t.Id
                    && (j.Status == "failed_terminal" || j.Status == "dead_letter") && j.CreatedAt >= since && j.CreatedAt <= now),
                latestAuditAt = scope.AuditLogs.AsNoTracking().Where(a => a.TenantId == t.Id)
                    .Select(a => (DateTimeOffset?)a.CreatedAt).Max()
            }).ToListAsync(ct);
            return Results.Ok(new { tenants });
        }).RequireAuthorization(EntraWebAuth.Owner);
    }
}
