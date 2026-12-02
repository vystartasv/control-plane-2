using System.Text.Json;
using Microsoft.AspNetCore.Authorization;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Web.Auth;
using M365Orchestrator.Workloads.SharePoint.TenantOperations;

namespace M365Orchestrator.Web;

internal static class PermissionInventoryApi
{
    public static void MapPermissionInventoryApi(this WebApplication app)
    {
        app.MapGet("/api/v1/tenants/{id:guid}/permission-register", async (Guid id, HttpContext http, PortalScope scope,
            IAuthorizationService authorization, WorkloadRegistry workloads, OrchestratorDb db,
            CancellationToken ct) =>
        {
            scope.IsOperator = (await authorization.AuthorizeAsync(http.User, EntraWebAuth.Owner)).Succeeded;
            var tenant = await scope.Tenants.AsNoTracking().SingleOrDefaultAsync(t => t.Id == id, ct);
            if (tenant is null) return Results.NotFound();

            GrantedScope[] grants;
            var grantsValid = true;
            try
            {
                using var grantDocument = JsonDocument.Parse(tenant.GrantedScopesJson);
                grantsValid = grantDocument.RootElement.ValueKind == JsonValueKind.Array;
                grants = grantsValid ? JsonSerializer.Deserialize<GrantedScope[]>(tenant.GrantedScopesJson) ?? [] : [];
            }
            catch (JsonException)
            {
                grants = [];
                grantsValid = false;
            }
            var grantStatus = !grantsValid ? "invalid"
                : tenant.ConsentStatus == "active" && tenant.LastHealthCheckAt is not null ? "observed"
                : "unavailable";

            List<PackageRequest> packages = [];
            if (scope.IsOperator)
                packages = await db.Packages.AsNoTracking().OrderBy(p => p.Name).ThenBy(p => p.Version)
                    .Select(p => new PackageRequest(p.Id, p.Name, p.Version, p.PermissionRequestsJson,
                        p.RequiresApproval, p.ApprovedAt)).ToListAsync(ct);

            return Results.Ok(new
            {
                tenantId = tenant.Id,
                tenantName = tenant.TenantName,
                consentStatus = tenant.ConsentStatus,
                lastConsentAt = tenant.LastConsentAt,
                lastHealthCheckAt = tenant.LastHealthCheckAt,
                grantObservationStatus = grantStatus,
                grantsAsOf = grantStatus == "observed" ? tenant.LastHealthCheckAt : null,
                observedGrants = grants,
                requiredPermissionsByWorkload = workloads.All.OrderBy(provider => provider.WorkloadType)
                    .Select(provider => new
                    {
                        workloadType = provider.WorkloadType,
                        feature = FeatureDescription(provider.WorkloadType),
                        permissions = provider.RequiredPermissions
                    }),
                packageRequestCatalogAvailable = scope.IsOperator,
                packagePermissionRequests = packages.Select(package => new
                {
                    package.Id,
                    package.Name,
                    package.Version,
                    package.RequiresApproval,
                    package.ApprovedAt,
                    permissions = ParsePackageRequests(package.PermissionRequestsJson)
                })
            });
        }).RequireAuthorization(EntraWebAuth.TenantViewer);
    }

    private static object[] ParsePackageRequests(string json)
    {
        try
        {
            using var document = JsonDocument.Parse(json);
            return document.RootElement.ValueKind == JsonValueKind.Array
                ? document.RootElement.EnumerateArray().Where(item => item.ValueKind == JsonValueKind.Object)
                    .Select(item => (object)new
                    {
                        resource = item.TryGetProperty("Resource", out var resource) ? resource.GetString() : null,
                        scope = item.TryGetProperty("Scope", out var permission) ? permission.GetString() : null,
                        appId = item.TryGetProperty("AppId", out var appId) ? appId.GetString() : null,
                        replyUrl = item.TryGetProperty("ReplyUrl", out var replyUrl) ? replyUrl.GetString() : null
                    }).ToArray()
                : [];
        }
        catch (JsonException) { return []; }
    }

    private static string FeatureDescription(string workloadType) => workloadType switch
    {
        "sharepoint" => "SharePoint tenant discovery, workspace management, governance, and SPFx deployments.",
        _ => $"Features provided by the {workloadType} workload."
    };

    private sealed record PackageRequest(Guid Id, string Name, string Version, string PermissionRequestsJson,
        bool RequiresApproval, DateTimeOffset? ApprovedAt);
}
