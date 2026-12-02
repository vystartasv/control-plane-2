using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.Authorization;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Domain;
using M365Orchestrator.Web.Auth;

namespace M365Orchestrator.Web;

internal static class BaselineOperationsApi
{
    private const int MaximumTenants = 50;
    private static readonly Regex AliasPattern = new("\\A[A-Za-z0-9_-]+\\z", RegexOptions.CultureInvariant);

    public static void MapBaselineOperationsApi(this WebApplication app)
    {
        var api = app.MapGroup("/api/v1/baselines");
        api.AddEndpointFilter(async (context, next) =>
        {
            var scope = context.HttpContext.RequestServices.GetRequiredService<PortalScope>();
            scope.IsOperator = (await context.HttpContext.RequestServices.GetRequiredService<IAuthorizationService>()
                .AuthorizeAsync(context.HttpContext.User, EntraWebAuth.Owner)).Succeeded;
            try { return await next(context); }
            catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
            catch (InvalidDataException ex) { return Results.BadRequest(new { error = ex.Message }); }
            catch (JsonException) { return Results.BadRequest(new { error = "Invalid JSON." }); }
            catch (DbUpdateConcurrencyException) { return Results.Conflict(new { error = "A record changed. Reload and retry." }); }
        });

        api.MapPost("/preview", async (BaselineInput input, HttpContext http, PortalScope scope,
            WorkloadRegistry workloads, IAntiforgery antiforgery, CancellationToken ct) =>
        {
            if (!await ValidateRequestAsync(http, antiforgery))
                return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
            if (!ValidSelection(input, out var error)) return Results.BadRequest(new { error });
            var results = await BuildPlansAsync(input, scope, workloads, requireOperator: false, ct);
            return Results.Ok(new { templateId = input.TemplateId, tenants = results.Select(ToPreviewResult) });
        }).RequireAuthorization(EntraWebAuth.TenantViewer);

        api.MapPost("/prepare", async (BaselineInput input, HttpContext http, PortalScope scope,
            WorkloadRegistry workloads, IAntiforgery antiforgery, CancellationToken ct) =>
        {
            if (!await ValidateRequestAsync(http, antiforgery))
                return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
            if (!ValidSelection(input, out var error)) return Results.BadRequest(new { error });
            var results = await BuildPlansAsync(input, scope, workloads, requireOperator: true, ct);
            var prepared = new List<PreparedTenant>();
            var now = DateTimeOffset.UtcNow;
            foreach (var result in results.Where(result => result.Error is null && result.Plan is not null))
            {
                var plan = result.Plan!;
                var manifest = new WorkspaceManifest
                {
                    TenantId = plan.Tenant.Id,
                    WorkloadType = plan.Provider.WorkloadType,
                    TargetResourceUri = plan.Target.ResourceUri,
                    ResourceAlias = plan.Target.Alias,
                    TemplateId = plan.Template.Id,
                    RequestedBy = scope.ActorId,
                    ApprovalStatus = "pending_approval",
                    ManifestJson = plan.Spec.GetRawText(),
                    DesiredHash = ManifestIdentity.Hash(plan.Spec),
                    ReviewDueAt = now.AddDays(WorkspaceTemplates.ReviewDays(plan.Template)),
                    CreatedAt = now,
                    UpdatedAt = now
                };
                scope.Db.Manifests.Add(manifest);
                scope.Audit(plan.Tenant.Id, "prepare_baseline", "create", manifestId: manifest.Id,
                    target: manifest.TargetResourceUri);
                prepared.Add(new PreparedTenant(plan.Tenant.Id, plan.Tenant.TenantName, manifest.Id,
                    manifest.ApprovalStatus, manifest.DesiredHash));
            }
            if (prepared.Count != 0) await scope.SaveAsync(ct);
            return Results.Ok(new { templateId = input.TemplateId, tenants = results.Select(result =>
                new PreparedResult(result.TenantId, result.TenantName, result.Error is null,
                    result.Error is null ? prepared.Single(item => item.TenantId == result.TenantId) : null,
                    result.Error)) });
        }).RequireAuthorization(EntraWebAuth.TenantOperator);
    }

    private static async Task<IReadOnlyList<TenantPlanResult>> BuildPlansAsync(BaselineInput input,
        PortalScope scope, WorkloadRegistry workloads, bool requireOperator, CancellationToken ct)
    {
        var results = new List<TenantPlanResult>(input.Tenants.Length);
        foreach (var targetInput in input.Tenants)
        {
            var tenant = await scope.Tenants.AsNoTracking().SingleOrDefaultAsync(t => t.Id == targetInput.TenantId, ct);
            if (tenant is null)
            {
                results.Add(new(targetInput.TenantId, null, null, null, null, null,
                    requireOperator ? "Tenant is unavailable or you do not have operator access." : "Tenant is outside your assigned scope."));
                continue;
            }
            if (requireOperator && !scope.CanOperate(tenant.EntraTenantId))
            {
                results.Add(new(tenant.Id, tenant.TenantName, null, null, null, null,
                    "Operator access is not assigned for this tenant."));
                continue;
            }
            if (tenant.ConsentStatus != "active")
            {
                results.Add(new(tenant.Id, tenant.TenantName, null, null, null, null,
                    "Tenant consent must be active before preparing a baseline."));
                continue;
            }

            var template = await scope.Db.WorkspaceTemplates.AsNoTracking().SingleOrDefaultAsync(t =>
                t.Slug == input.TemplateId && t.IsEnabled && (t.TenantId == null || t.TenantId == tenant.Id), ct);
            if (template is null)
            {
                results.Add(new(tenant.Id, tenant.TenantName, null, null, null, null,
                    "The selected baseline is unavailable for this tenant."));
                continue;
            }

            IM365WorkloadProvider provider;
            try { provider = workloads.Get(template.WorkloadType); }
            catch (ArgumentException)
            {
                results.Add(new(tenant.Id, tenant.TenantName, template.WorkloadType, null, null, null,
                    "The selected baseline uses an unsupported workload."));
                continue;
            }
            var error = ValidateValues(template, targetInput);
            if (error is null && targetInput.ThemeName is { Length: > 0 } themeName
                && (targetInput.ThemeMode is not ("tenantExisting" or "siteBuiltIn")
                    || !IsDiscoveredTheme(tenant.DiscoveredThemesJson, targetInput.ThemeMode, themeName)))
                error = "Select a theme discovered for this tenant.";
            if (error is not null)
            {
                results.Add(new(tenant.Id, tenant.TenantName, template.WorkloadType, null,
                    provider.RequiredPermissions, null, error));
                continue;
            }

            var spec = WorkspaceTemplates.Build(template, tenant, new WorkspaceRequestInput(tenant.Id, template.Slug,
                targetInput.Title.Trim(), targetInput.Alias.Trim(), targetInput.Owner.Trim(), targetInput.BackupOwner.Trim(),
                targetInput.HubSiteId, targetInput.ThemeMode, targetInput.ThemeName));
            var validation = await provider.ValidateManifestAsync(spec, ct);
            if (!validation.IsValid)
            {
                results.Add(new(tenant.Id, tenant.TenantName, provider.WorkloadType, null, provider.RequiredPermissions,
                    null, string.Join(" ", validation.Errors)));
                continue;
            }

            var target = provider.GetManifestTarget(tenant.ToContext(), spec);
            if (await scope.Db.Manifests.AsNoTracking().AnyAsync(m => m.TenantId == tenant.Id
                    && m.WorkloadType == provider.WorkloadType && m.TargetResourceUri == target.ResourceUri, ct))
            {
                results.Add(new(tenant.Id, tenant.TenantName, provider.WorkloadType, null, provider.RequiredPermissions,
                    null, "A workspace already uses this target URL."));
                continue;
            }
            var existing = await scope.Db.Manifests.AsNoTracking().Where(m => m.TenantId == tenant.Id
                    && m.WorkloadType == provider.WorkloadType).OrderBy(m => m.ResourceAlias)
                .Select(m => new ExistingManifest(m.Id, m.ResourceAlias, m.DesiredHash, m.AppliedHash, m.ApprovalStatus))
                .ToListAsync(ct);
            results.Add(new(tenant.Id, tenant.TenantName, provider.WorkloadType, spec,
                provider.RequiredPermissions, new PlanDetails(target.ResourceUri, target.Alias,
                    ManifestIdentity.Hash(spec), existing), null, new Plan(tenant, template, provider, target, spec)));
        }
        return results;
    }

    private static string? ValidateValues(WorkspaceTemplate template, TargetInput input)
    {
        var alias = input.Alias?.Trim() ?? "";
        var prefix = WorkspaceTemplates.Prefix(template);
        var owner = input.Owner?.Trim() ?? "";
        var backup = input.BackupOwner?.Trim() ?? "";
        if (string.IsNullOrWhiteSpace(input.Title) || input.Title.Trim().Length > 255
            || alias.Length > 120 || !AliasPattern.IsMatch(alias)
            || !alias.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
            || string.IsNullOrWhiteSpace(owner) || owner.Length > 254 || !System.Net.Mail.MailAddress.TryCreate(owner, out _)
            || string.IsNullOrWhiteSpace(backup) || backup.Length > 254 || !System.Net.Mail.MailAddress.TryCreate(backup, out _)
            || string.Equals(owner, backup, StringComparison.OrdinalIgnoreCase))
            return $"Enter a title, an alias starting with {prefix}, and distinct valid primary and backup owner email addresses.";
        return null;
    }

    private static bool IsDiscoveredTheme(string json, string mode, string name)
    {
        try
        {
            using var document = JsonDocument.Parse(json);
            return document.RootElement.ValueKind == JsonValueKind.Array
                && document.RootElement.EnumerateArray().Any(theme => theme.ValueKind == JsonValueKind.Object
                    && theme.TryGetProperty("name", out var foundName) && foundName.ValueKind == JsonValueKind.String
                    && string.Equals(foundName.GetString(), name, StringComparison.Ordinal)
                    && theme.TryGetProperty("isCustom", out var custom)
                    && (custom.ValueKind == JsonValueKind.True) == (mode == "tenantExisting"));
        }
        catch (JsonException) { return false; }
    }

    private static object ToPreviewResult(TenantPlanResult result) => new
    {
        tenantId = result.TenantId,
        tenantName = result.TenantName,
        isValid = result.Error is null,
        errors = result.Error is null ? Array.Empty<string>() : new[] { result.Error },
        workloadType = result.WorkloadType,
        requiredPermissions = result.RequiredPermissions ?? Array.Empty<string>(),
        desiredManifest = result.Spec,
        plan = result.Details
    };

    private static bool ValidSelection(BaselineInput input, out string error)
    {
        if (string.IsNullOrWhiteSpace(input.TemplateId) || input.TemplateId.Length > 100)
        {
            error = "Select a valid baseline.";
            return false;
        }
        if (input.Tenants is null || input.Tenants.Length is < 1 or > MaximumTenants)
        {
            error = $"Select between 1 and {MaximumTenants} tenants.";
            return false;
        }
        if (input.Tenants.Any(target => target is null || target.TenantId == Guid.Empty))
        {
            error = "Each selected tenant must have an ID.";
            return false;
        }
        if (input.Tenants.Select(target => target.TenantId).Distinct().Count() != input.Tenants.Length)
        {
            error = "A tenant can appear only once in a baseline selection.";
            return false;
        }
        error = "";
        return true;
    }

    private static async Task<bool> ValidateRequestAsync(HttpContext http, IAntiforgery antiforgery)
    {
        try { await antiforgery.ValidateRequestAsync(http); return true; }
        catch (AntiforgeryValidationException) { return false; }
    }

    private sealed record BaselineInput(string TemplateId, TargetInput[] Tenants);
    private sealed record TargetInput(Guid TenantId, string Title, string Alias, string Owner, string BackupOwner,
        string? HubSiteId = null, string? ThemeMode = null, string? ThemeName = null);
    private sealed record Plan(Tenant Tenant, WorkspaceTemplate Template, IM365WorkloadProvider Provider,
        ManifestTarget Target, JsonElement Spec);
    private sealed record PlanDetails(string TargetResourceUri, string Alias, string DesiredHash,
        IReadOnlyList<ExistingManifest> ExistingWorkspaces);
    private sealed record ExistingManifest(Guid Id, string ResourceAlias, string DesiredHash, string? AppliedHash,
        string ApprovalStatus);
    private sealed record TenantPlanResult(Guid TenantId, string? TenantName, string? WorkloadType,
        JsonElement? Spec, IReadOnlyList<string>? RequiredPermissions, PlanDetails? Details, string? Error, Plan? Plan = null);
    private sealed record PreparedTenant(Guid TenantId, string TenantName, Guid ManifestId,
        string ApprovalStatus, string DesiredHash);
    private sealed record PreparedResult(Guid TenantId, string? TenantName, bool IsValid,
        PreparedTenant? Prepared, string? Error);
}
