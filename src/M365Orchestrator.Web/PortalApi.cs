using System.Security.Claims;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Options;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Web.Auth;
using M365Orchestrator.Workloads.SharePoint.TenantOperations;
using Npgsql;
using StackExchange.Redis;

namespace M365Orchestrator.Web;

internal static class PortalApi
{
    private static readonly string[] Rings = ["canary", "wave_1", "all"];
    private static readonly string[] RetryableStatuses = ["failed_terminal", "dead_letter", "failed_retriable"];

    public static void MapPortalApi(this WebApplication app)
    {
        var api = app.MapGroup("/api/v1").RequireAuthorization(EntraWebAuth.TenantViewer);
        api.AddEndpointFilter(async (context, next) =>
        {
            var http = context.HttpContext;
            var auth = http.RequestServices.GetRequiredService<IAuthorizationService>();
            http.RequestServices.GetRequiredService<PortalScope>().IsOperator =
                (await auth.AuthorizeAsync(http.User, EntraWebAuth.Owner)).Succeeded;
            if (HttpMethods.IsPost(http.Request.Method) || HttpMethods.IsPut(http.Request.Method)
                || HttpMethods.IsDelete(http.Request.Method) || HttpMethods.IsPatch(http.Request.Method))
            {
                try { await http.RequestServices.GetRequiredService<IAntiforgery>().ValidateRequestAsync(http); }
                catch (AntiforgeryValidationException) { return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." }); }
                var tenantId = http.RequestServices.GetRequiredService<PortalScope>().CallerTenantId;
                var config = http.RequestServices.GetRequiredService<IConfiguration>();
                var requestDb = http.RequestServices.GetRequiredService<OrchestratorDb>();
                if (config.GetValue<bool>("DEMO_MODE") && tenantId is Guid callerTenant)
                {
                    var demoTenant = await requestDb.Tenants.AsNoTracking().SingleOrDefaultAsync(
                        t => t.EntraTenantId == callerTenant && t.IsDemoTenant, http.RequestAborted);
                    if (demoTenant is not null)
                    {
                        var limit = Math.Clamp(config.GetValue<int?>("DEMO_HOURLY_JOB_LIMIT") ?? 60, 1, 10_000);
                        var count = await requestDb.Jobs.CountAsync(j => j.TenantId == demoTenant.Id
                            && j.CreatedAt >= DateTimeOffset.UtcNow.AddHours(-1), http.RequestAborted);
                        if (count >= limit) return Results.StatusCode(StatusCodes.Status429TooManyRequests);
                    }
                }
            }
            try { return await next(context); }
            catch (ArgumentException ex) { return Results.BadRequest(new { error = ex.Message }); }
            catch (InvalidDataException ex) { return Results.BadRequest(new { error = ex.Message }); }
            catch (JsonException) { return Results.BadRequest(new { error = "Invalid JSON." }); }
            catch (DbUpdateConcurrencyException)
            {
                return Results.Conflict(new { error = "This record was updated concurrently. Reload and retry." });
            }
            catch (DbUpdateException ex) when (ex.InnerException is PostgresException { SqlState: PostgresErrorCodes.UniqueViolation })
            {
                return Results.Conflict(new { error = "This record already exists. Reload and retry." });
            }
        });

        api.MapGet("/session", async (HttpContext http, IAntiforgery antiforgery, IAuthorizationService auth) =>
            Results.Ok(new
            {
                requestToken = antiforgery.GetAndStoreTokens(http).RequestToken,
                isOperator = (await auth.AuthorizeAsync(http.User, EntraWebAuth.Owner)).Succeeded,
                canViewTenants = (await auth.AuthorizeAsync(http.User, EntraWebAuth.TenantViewer)).Succeeded,
                canOperateTenants = (await auth.AuthorizeAsync(http.User, EntraWebAuth.TenantOperator)).Succeeded,
                canApproveTenants = (await auth.AuthorizeAsync(http.User, EntraWebAuth.TenantApprover)).Succeeded,
                isCustomerAdmin = (await auth.AuthorizeAsync(http.User, EntraWebAuth.CustomerAdmin)).Succeeded,
                entraTenantId = EntraWebAuth.GetTenantId(http.User)
            }));
        api.MapGet("/tenants", async (PortalScope scope, CancellationToken ct) =>
        {
            var tenants = scope.Tenants.AsNoTracking().OrderBy(t => t.TenantName);
            var rows = await tenants.ToListAsync(ct);
            return Results.Ok(rows.Select(t => new
            {
                t.Id, t.EntraTenantId, t.TenantName, t.DefaultDomain, t.SpoRootUrl, t.SpoAdminUrl, t.AppCatalogUrl,
                t.ConsentStatus, t.GrantedScopesJson, t.DiscoveredThemesJson, t.DiscoveredLabelsJson,
                t.DefaultApproversJson, t.IsDemoTenant, t.ExpiresAt, t.LastConsentAt, t.LastHealthCheckAt,
                t.LastError, t.CreatedAt, t.UpdatedAt, metadataJson = scope.IsOperator ? t.MetadataJson : null,
                canView = true, canOperate = scope.CanOperate(t.EntraTenantId),
                canApprove = scope.CanApprove(t.EntraTenantId)
            }));
        });
        api.MapPost("/tenants/{id:guid}/health-check", QueueHealthAsync).RequireAuthorization(EntraWebAuth.TenantOperator);
        api.MapPut("/tenants/{id:guid}/approvers", SaveApproversAsync).RequireAuthorization(EntraWebAuth.Owner);
        api.MapPost("/tenants/{id:guid}/drift-scan", QueueDriftAsync).RequireAuthorization(EntraWebAuth.TenantOperator);
        api.MapPost("/tenants/{id:guid}/capture", CaptureAsync).RequireAuthorization(EntraWebAuth.TenantOperator);
        api.MapGet("/tenants/{id:guid}/governance-report", GovernanceReportAsync);
        api.MapGet("/tenants/{id:guid}/governance-report.pdf", GovernancePdfReportAsync);
        api.MapGet("/templates", async (PortalScope scope, Guid? tenantId, CancellationToken ct) =>
        {
            var templates = scope.Templates.AsNoTracking();
            if (tenantId is Guid selectedTenant)
            {
                if (!await scope.Tenants.AnyAsync(t => t.Id == selectedTenant, ct)) return Results.NotFound();
                templates = templates.Where(t => t.TenantId == null || t.TenantId == selectedTenant);
            }
            return Results.Ok(await templates.OrderBy(t => t.Name)
                .Select(t => new { id = t.Slug, t.Name, summary = t.Description, t.RequiresApproval,
                    prefix = WorkspaceTemplates.Prefix(t) }).ToListAsync(ct));
        });
        api.MapPost("/templates", CreateTemplateAsync).RequireAuthorization(EntraWebAuth.Owner);
        api.MapGet("/manifests", async (PortalScope scope, Guid? tenantId, CancellationToken ct) =>
            Results.Ok(await scope.Manifests.AsNoTracking().Where(m => tenantId == null || m.TenantId == tenantId)
                .OrderByDescending(m => m.UpdatedAt).Take(250).ToListAsync(ct)));
        api.MapPost("/manifests", SaveManifestAsync).RequireAuthorization(EntraWebAuth.TenantOperator);
        api.MapPost("/manifests/{id:guid}/plan", (Guid id, PortalScope scope, CancellationToken ct) =>
            QueueManifestAsync(id, "plan", scope, ct)).RequireAuthorization(EntraWebAuth.TenantOperator);
        api.MapPost("/manifests/{id:guid}/reconcile", (Guid id, PortalScope scope, CancellationToken ct) =>
            QueueManifestAsync(id, "apply", scope, ct)).RequireAuthorization(EntraWebAuth.TenantOperator);
        api.MapPost("/manifests/{id:guid}/lifecycle", LifecycleAsync).RequireAuthorization(EntraWebAuth.TenantOperator);
        api.MapPost("/manifests/{id:guid}/approval", ApproveManifestAsync).RequireAuthorization(EntraWebAuth.TenantApprover);

        api.MapGet("/packages", async (PortalScope scope, CancellationToken ct) =>
            Results.Ok(await scope.Db.Packages.AsNoTracking().OrderByDescending(p => p.CreatedAt)
                .Select(p => new { p.Id, p.Name, p.SolutionId, p.Version, p.Sha256, p.PermissionRequestsJson,
                    p.RequiresApproval, p.ApprovedAt, p.ApprovedBy }).Take(250).ToListAsync(ct)))
            .RequireAuthorization(EntraWebAuth.Owner);
        api.MapPost("/packages", UploadAsync).RequireAuthorization(EntraWebAuth.Owner);
        api.MapPost("/packages/{id:guid}/approve", ApprovePackageAsync).RequireAuthorization(EntraWebAuth.Owner);
        api.MapPost("/packages/{id:guid}/deploy", DeployAsync).RequireAuthorization(EntraWebAuth.Owner);
        api.MapPost("/rollouts", RolloutAsync).RequireAuthorization(EntraWebAuth.Owner);
        api.MapGet("/settings", ReadSettingsAsync).RequireAuthorization(EntraWebAuth.Owner);
        api.MapPut("/settings/{key}", SaveSettingAsync).RequireAuthorization(EntraWebAuth.Owner);

        api.MapGet("/jobs", async (PortalScope scope, Guid? tenantId, string? status, CancellationToken ct) =>
            Results.Ok(await scope.Jobs.AsNoTracking().Where(j => (tenantId == null || j.TenantId == tenantId)
                && (status == null || j.Status == status)).OrderByDescending(j => j.CreatedAt).Take(100)
                .Select(j => new { j.Id, j.TenantId, j.WorkspaceManifestId, j.JobType, j.Mode, j.Status,
                    j.Attempts, j.LastError, j.ResultJson, j.CreatedAt }).ToListAsync(ct)));
        api.MapGet("/jobs/{id:guid}", async (Guid id, PortalScope scope, CancellationToken ct) =>
        {
            var job = await scope.Jobs.AsNoTracking().Where(j => j.Id == id)
                .Select(j => new { j.Id, j.TenantId, j.WorkspaceManifestId, j.JobType, j.Mode, j.Status,
                    j.Attempts, j.LastError, j.ResultJson, j.CreatedAt }).SingleOrDefaultAsync(ct);
            return job is null ? Results.NotFound() : Results.Ok(job);
        });
        api.MapPost("/jobs/{id:guid}/retry", RetryAsync).RequireAuthorization(EntraWebAuth.TenantOperator);
        api.MapGet("/audit-logs", async (PortalScope scope, Guid? tenantId, Guid? jobId,
            DateTimeOffset? from, DateTimeOffset? to, CancellationToken ct) =>
        {
            if ((from is null) != (to is null) || from is { } start && to is { } end && start >= end)
                return Results.BadRequest(new { error = "Provide both a start time and an end time, with the end after the start." });
            var query = scope.AuditLogs.AsNoTracking()
                .Where(a => (tenantId == null || a.TenantId == tenantId) && (jobId == null || a.JobId == jobId));
            if (from is { } fromValue) query = query.Where(a => a.CreatedAt >= fromValue);
            if (to is { } toValue) query = query.Where(a => a.CreatedAt < toValue);
            return Results.Ok(await query.OrderByDescending(a => a.CreatedAt).Take(100)
                .Select(a => new
                {
                    a.Id, a.JobId, a.TenantId, a.WorkspaceManifestId, a.WorkloadType, a.ActorType,
                    ActorId = scope.IsOperator ? a.ActorId : null,
                    a.Step, a.Action, a.TargetRef, a.SpRequestGuid, a.DiffJson, a.CreatedAt
                }).ToListAsync(ct));
        });
        api.MapGet("/tenants/{id:guid}/audit-export.csv", AuditExportAsync);

        app.MapPost("/api/v1/manifests/{id:guid}/attest", AttestAsync)
            .RequireAuthorization(EntraWebAuth.TenantOperator);
    }

    private static async Task<IResult> ReadSettingsAsync(OrchestratorDb db, IConfiguration configuration, IDataProtectionProvider protection,
        CancellationToken ct)
    {
        var values = new Dictionary<string, object?>();
        foreach (var key in RuntimeSettings.RuntimeKeys.Keys.Concat(RuntimeSettings.SecretRuntimeKeys.Keys))
        {
            var value = await RuntimeSettings.GetRuntimeValueAsync(db, key, protection, ct);
            if (value is null && RuntimeSettings.RuntimeKeys.TryGetValue(key, out var configurationKey))
            {
                if (configurationKey.EndsWith("Urls", StringComparison.Ordinal)
                    || configurationKey.EndsWith("Recipients", StringComparison.Ordinal)
                    || configurationKey.EndsWith("Scopes", StringComparison.Ordinal))
                {
                    var configured = configuration.GetSection(configurationKey).Get<string[]>();
                    if (configured is not null) value = JsonSerializer.SerializeToElement(configured);
                }
                else if (configuration[configurationKey] is { } configured)
                    value = (key is "demo_mode" or "smtp_enable_ssl" or "scheduler_auto_remediate") && bool.TryParse(configured, out var boolean)
                        ? JsonSerializer.SerializeToElement(boolean)
                        : (key is "smtp_port" or "demo_workspace_limit" or "demo_hourly_job_limit" or "demo_ttl_hours")
                            && int.TryParse(configured, out var number)
                            ? JsonSerializer.SerializeToElement(number)
                            : JsonSerializer.SerializeToElement(configured);
            }
            values[key] = RuntimeSettings.SecretRuntimeKeys.ContainsKey(key)
                ? new { configured = (value is { ValueKind: JsonValueKind.String } && !string.IsNullOrEmpty(value.Value.GetString()))
                    || !string.IsNullOrEmpty(configuration[RuntimeSettings.SecretRuntimeKeys[key]]) }
                : value is null ? null : JsonSerializer.Deserialize<object>(value.Value.GetRawText());
        }
        return Results.Ok(values);
    }

    private static async Task<IResult> SaveSettingAsync(string key, SettingInput input, HttpContext http,
        OrchestratorDb db, IConfiguration configuration, IDataProtectionProvider protection, CancellationToken ct)
    {
        if (input.Value.ValueKind == JsonValueKind.Undefined)
            return Results.BadRequest(new { error = "A setting value is required." });
        var value = input.Value;
        var text = value.ValueKind == JsonValueKind.String
            ? key == "smtp_password" ? value.GetString() ?? "" : value.GetString()?.Trim() ?? ""
            : "";
        if (key == "allowed_webhook_urls")
        {
            if (value.ValueKind != JsonValueKind.Array || value.GetArrayLength() > 25)
                return Results.BadRequest(new { error = "Provide up to 25 HTTPS webhook URLs." });
            var urls = value.EnumerateArray().Select(item => item.ValueKind == JsonValueKind.String ? item.GetString() : null)
                .ToArray();
            if (urls.Any(url => !IsAllowedWebhook(url)) || urls.Distinct(StringComparer.Ordinal).Count() != urls.Length)
                return Results.BadRequest(new { error = "Each webhook must be a distinct HTTPS URL without credentials or a fragment." });
        }
        else if (key == "allowed_email_recipients")
        {
            if (value.ValueKind != JsonValueKind.Array || value.GetArrayLength() > 100)
                return Results.BadRequest(new { error = "Provide up to 100 allowed recipient email addresses." });
            var recipients = value.EnumerateArray().Select(item => item.ValueKind == JsonValueKind.String ? item.GetString() : null)
                .ToArray();
            if (recipients.Any(email => !System.Net.Mail.MailAddress.TryCreate(email, out _))
                || recipients.Distinct(StringComparer.OrdinalIgnoreCase).Count() != recipients.Length)
                return Results.BadRequest(new { error = "Each recipient must be a distinct valid email address." });
        }
        else if (key == "allowed_graph_scopes")
        {
            if (value.ValueKind != JsonValueKind.Array || value.GetArrayLength() > 100)
                return Results.BadRequest(new { error = "Provide up to 100 allowed Graph scopes." });
            var scopes = value.EnumerateArray().Select(item => item.ValueKind == JsonValueKind.String ? item.GetString() : null)
                .ToArray();
            if (scopes.Any(scope => scope is null || scope.Length > 128
                    || !Regex.IsMatch(scope, "\\A[A-Za-z][A-Za-z0-9.]*\\z", RegexOptions.CultureInvariant))
                || scopes.Distinct(StringComparer.OrdinalIgnoreCase).Count() != scopes.Length)
                return Results.BadRequest(new { error = "Each scope must be a distinct Graph scope name." });
        }
        else if (key == "approver_webhook_url")
        {
            if (value.ValueKind is not (JsonValueKind.String or JsonValueKind.Null)
                || (text.Length > 0 && (!IsAllowedWebhook(text)
                    || configuration.GetSection("Notifications:AllowedWebhookUrls").Get<string[]>()?.Contains(text, StringComparer.Ordinal) != true)))
                return Results.BadRequest(new { error = "The approver webhook must be HTTPS and present in the allowed webhook list." });
        }
        else if (key is "smtp_host" or "smtp_username" or "smtp_from_address" or "smtp_password")
        {
            if (value.ValueKind is not (JsonValueKind.String or JsonValueKind.Null) || text.Length > (key == "smtp_password" ? 1024 : 254))
                return Results.BadRequest(new { error = "Enter a valid text value for this setting." });
            if (key == "smtp_from_address" && text.Length > 0 && !System.Net.Mail.MailAddress.TryCreate(text, out _))
                return Results.BadRequest(new { error = "Enter a valid sender email address." });
        }
        else if (key == "smtp_port")
        {
            if (value.ValueKind != JsonValueKind.Number || !value.TryGetInt32(out var port) || port is < 1 or > 65535)
                return Results.BadRequest(new { error = "SMTP port must be between 1 and 65535." });
        }
        else if (key is "smtp_enable_ssl" or "demo_mode" or "scheduler_auto_remediate")
        {
            if (value.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
                return Results.BadRequest(new { error = "This setting must be enabled or disabled." });
        }
        else if (key is "demo_workspace_limit" or "demo_hourly_job_limit" or "demo_ttl_hours")
        {
            var maximum = key == "demo_ttl_hours" ? 8760 : 10000;
            if (value.ValueKind != JsonValueKind.Number || !value.TryGetInt32(out var limit) || limit is < 1 || limit > maximum)
                return Results.BadRequest(new { error = $"This demo setting must be between 1 and {maximum}." });
        }
        else
            return Results.NotFound();

        await RuntimeSettings.SaveRuntimeAsync(db, configuration, protection, key, value,
            http.User.FindFirstValue(ClaimTypes.NameIdentifier), ct);
        await db.SaveChangesAsync(ct);
        return Results.NoContent();
    }

    private static bool IsAllowedWebhook(string? value) => Uri.TryCreate(value, UriKind.Absolute, out var uri)
        && uri.Scheme == Uri.UriSchemeHttps && uri.UserInfo.Length == 0 && uri.Fragment.Length == 0;

    private static async Task<IResult> SaveApproversAsync(Guid id, ApproversInput input, PortalScope scope,
        CancellationToken ct)
    {
        var tenant = await scope.Tenants.SingleOrDefaultAsync(t => t.Id == id && t.ConsentStatus == "active", ct);
        if (tenant is null) return Results.NotFound();
        var recipients = input.Emails?.Select(email => email?.Trim()).ToArray() ?? [];
        if (recipients.Length > 20 || recipients.Any(email => !System.Net.Mail.MailAddress.TryCreate(email, out _)
                || email!.Length > 254)
            || recipients.Distinct(StringComparer.OrdinalIgnoreCase).Count() != recipients.Length)
            return Results.BadRequest(new { error = "Enter up to 20 distinct valid approver email addresses." });
        tenant.DefaultApproversJson = JsonSerializer.Serialize(recipients);
        tenant.UpdatedAt = DateTimeOffset.UtcNow;
        scope.Audit(tenant.Id, "save_default_approvers", "update", target: tenant.TenantName);
        await scope.SaveAsync(ct);
        return Results.Ok(new { tenant.DefaultApproversJson });
    }

    public static void MapWorkspaceRequests(this WebApplication app)
    {
        var requests = app.MapGroup("/api/v1/requests").RequireAuthorization("TenantViewerOrCustomerAdmin");
        requests.AddEndpointFilter(async (context, next) =>
        {
            var http = context.HttpContext;
            var auth = http.RequestServices.GetRequiredService<IAuthorizationService>();
            http.RequestServices.GetRequiredService<PortalScope>().IsOperator =
                (await auth.AuthorizeAsync(http.User, EntraWebAuth.Owner)).Succeeded;
            return await next(context);
        });
        requests.MapGet("/context", async (Guid? tenantId, PortalScope scope, CancellationToken ct) =>
        {
            var tenantQuery = scope.Tenants.AsNoTracking();
            var tenant = tenantId is Guid selectedTenant
                ? await tenantQuery.SingleOrDefaultAsync(t => t.Id == selectedTenant && t.ConsentStatus == "active", ct)
                : scope.CallerTenantId is Guid callerTenant
                    ? await tenantQuery.SingleOrDefaultAsync(t => t.EntraTenantId == callerTenant
                        && t.ConsentStatus == "active", ct)
                    : null;
            return tenant is null ? Results.NotFound() : Results.Ok(new
            {
                tenant = new { tenant.Id, tenant.EntraTenantId, tenant.TenantName, tenant.DefaultDomain },
                themes = ReadThemes(tenant.DiscoveredThemesJson),
                templates = await scope.Db.WorkspaceTemplates.AsNoTracking().Where(t => t.IsEnabled
                        && (t.TenantId == null || t.TenantId == tenant.Id))
                    .OrderBy(t => t.Name).Select(t => new { id = t.Slug, t.Name, summary = t.Description,
                        t.RequiresApproval, prefix = WorkspaceTemplates.Prefix(t) }).ToListAsync(ct),
                existingAliases = await scope.Manifests.AsNoTracking().Where(m => m.TenantId == tenant.Id)
                    .Select(m => m.ResourceAlias).ToListAsync(ct),
                workspaces = await scope.Manifests.AsNoTracking().Where(m => m.TenantId == tenant.Id)
                    .OrderBy(m => m.ResourceAlias).Select(m => new { m.Id, m.ResourceAlias, m.ApprovalStatus,
                        m.LifecycleState, m.AttestationStatus, m.ReviewDueAt }).ToListAsync(ct)
            });
        });
        requests.MapGet("/token", (HttpContext http, IAntiforgery antiforgery) =>
            Results.Ok(new { requestToken = antiforgery.GetAndStoreTokens(http).RequestToken }));
        requests.MapGet("/alias/{templateId}/{alias}", async (string templateId, string alias, Guid? tenantId, PortalScope scope,
            WorkloadRegistry workloads, CancellationToken ct) =>
        {
            var tenantQuery = scope.Tenants;
            var tenant = tenantId is Guid selectedTenant
                ? await tenantQuery.SingleOrDefaultAsync(t => t.Id == selectedTenant && t.ConsentStatus == "active", ct)
                : scope.CallerTenantId is Guid callerTenant
                    ? await tenantQuery.SingleOrDefaultAsync(t => t.EntraTenantId == callerTenant
                        && t.ConsentStatus == "active", ct)
                    : null;
            if (tenant is null) return Results.NotFound();
            var template = await scope.Db.WorkspaceTemplates.AsNoTracking().SingleOrDefaultAsync(t => t.Slug == templateId
                && t.IsEnabled && (t.TenantId == null || t.TenantId == tenant.Id), ct);
            if (template is null) return Results.NotFound();
            if (!Regex.IsMatch(alias, "\\A[A-Za-z0-9_-]{1,120}\\z", RegexOptions.CultureInvariant)
                || !alias.StartsWith(WorkspaceTemplates.Prefix(template), StringComparison.OrdinalIgnoreCase))
                return Results.BadRequest(new { error = "Enter an alias using the template prefix and letters, numbers, hyphens or underscores." });
            if (await scope.Manifests.AnyAsync(m => m.TenantId == tenant.Id
                && m.ResourceAlias.ToLower() == alias.ToLower(), ct)) return Results.Ok(new { exists = true });
            return Results.Ok(new { exists = await workloads.Get("sharepoint").SiteAliasExistsAsync(tenant.ToContext(), alias, ct) });
        });
        requests.MapPost("/", CreateWorkspaceRequestAsync).RequireAuthorization(EntraWebAuth.TenantOperator);
    }

    private static async Task<IResult> CreateWorkspaceRequestAsync(HttpContext http, WorkspaceRequestInput input,
        PortalScope scope, WorkloadRegistry workloads, IConfiguration configuration,
        IAntiforgery antiforgery, CancellationToken ct)
    {
        try { await antiforgery.ValidateRequestAsync(http); }
        catch (AntiforgeryValidationException)
        {
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        }
        var tenant = await scope.Tenants.SingleOrDefaultAsync(t => t.Id == input.TenantId
            && t.ConsentStatus == "active", ct);
        if (tenant is null || !scope.CanOperate(tenant.EntraTenantId))
            return Results.NotFound();
        if (configuration.GetValue<bool>("DEMO_MODE") && tenant.IsDemoTenant)
        {
            var limit = Math.Clamp(configuration.GetValue<int?>("DEMO_TENANT_WORKSPACE_LIMIT") ?? 10, 1, 10_000);
            if (await scope.Manifests.CountAsync(m => m.TenantId == tenant.Id, ct) >= limit)
                return Results.Conflict(new { error = "This evaluation tenant has reached its workspace limit." });
            var jobLimit = Math.Clamp(configuration.GetValue<int?>("DEMO_HOURLY_JOB_LIMIT") ?? 60, 1, 10_000);
            if (await scope.Jobs.CountAsync(j => j.TenantId == tenant.Id
                && j.CreatedAt >= DateTimeOffset.UtcNow.AddHours(-1), ct) >= jobLimit)
                return Results.StatusCode(StatusCodes.Status429TooManyRequests);
        }
        var template = await scope.Db.WorkspaceTemplates.SingleOrDefaultAsync(item => item.Slug == input.TemplateId
            && item.IsEnabled && (item.TenantId == null || item.TenantId == tenant.Id), ct);
        if (template is null)
            return Results.BadRequest(new { error = "Select a supported workspace template." });
        if (input.ThemeName is { Length: > 0 }
            && (input.ThemeMode is not ("tenantExisting" or "siteBuiltIn")
                || !IsDiscoveredTheme(tenant.DiscoveredThemesJson, input.ThemeMode, input.ThemeName)))
            return Results.BadRequest(new { error = "Select a theme discovered for this tenant." });
        var alias = input.Alias?.Trim() ?? "";
        var owner = input.Owner?.Trim() ?? "";
        var backupOwner = input.BackupOwner?.Trim() ?? "";
        if (string.IsNullOrWhiteSpace(input.Title) || input.Title.Trim().Length > 255 ||
            alias.Length > 120 || !Regex.IsMatch(alias, "\\A[A-Za-z0-9_-]+\\z", RegexOptions.CultureInvariant) ||
            !alias.StartsWith(WorkspaceTemplates.Prefix(template), StringComparison.OrdinalIgnoreCase) ||
            string.IsNullOrWhiteSpace(owner) || owner.Length > 254 || !System.Net.Mail.MailAddress.TryCreate(owner, out _) ||
            string.IsNullOrWhiteSpace(backupOwner) || backupOwner.Length > 254 || !System.Net.Mail.MailAddress.TryCreate(backupOwner, out _) ||
            string.Equals(owner, backupOwner, StringComparison.OrdinalIgnoreCase))
            return Results.BadRequest(new { error = $"Enter a title, an alias starting with {WorkspaceTemplates.Prefix(template)}, and distinct valid primary and backup owner email addresses." });

        var provider = workloads.Get("sharepoint");
        input = input with { Alias = alias, Title = input.Title.Trim(), Owner = owner, BackupOwner = backupOwner };
        var spec = WorkspaceTemplates.Build(template, tenant, input);
        var validation = await provider.ValidateManifestAsync(spec, ct);
        if (!validation.IsValid)
            return Results.BadRequest(new { errors = validation.Errors });
        var target = provider.GetManifestTarget(tenant.ToContext(), spec);
        if (await scope.Manifests.AnyAsync(m => m.TenantId == tenant.Id && m.ResourceAlias.ToLower() == alias.ToLower(), ct))
            return Results.Conflict(new { error = "A workspace already uses this site URL." });

        var manifest = new WorkspaceManifest
        {
            TenantId = tenant.Id, WorkloadType = provider.WorkloadType, TargetResourceUri = target.ResourceUri,
            ResourceAlias = target.Alias, TemplateId = template.Id, RequestedBy = scope.ActorId,
            ApprovalStatus = template.RequiresApproval ? "pending_approval" : "approved",
            ManifestJson = spec.GetRawText(), DesiredHash = ManifestIdentity.Hash(spec),
            ReviewDueAt = DateTimeOffset.UtcNow.AddDays(WorkspaceTemplates.ReviewDays(template))
        };
        scope.Db.Manifests.Add(manifest);
        Job? job = null;
        var notificationQueued = false;
        if (!template.RequiresApproval)
        {
            job = scope.Store.Enqueue(tenant.Id, JobTypes.Reconcile, manifest.Id,
                payload: new ManifestJobInput(manifest.DesiredHash), workloadType: manifest.WorkloadType);
        }
        else if (configuration["Notifications:ApproverWebhookUrl"] is { Length: > 0 } webhook
            && configuration.GetSection("Notifications:AllowedWebhookUrls").Get<string[]>()?.Contains(webhook, StringComparer.Ordinal) == true
            && Uri.TryCreate(webhook, UriKind.Absolute, out var webhookUri) && webhookUri.Scheme == Uri.UriSchemeHttps
            && webhookUri.UserInfo.Length == 0 && webhookUri.Fragment.Length == 0)
        {
            string[] approvers;
            try { approvers = JsonSerializer.Deserialize<string[]>(tenant.DefaultApproversJson) ?? []; }
            catch (JsonException) { approvers = []; }
            job = scope.Store.Enqueue(tenant.Id, "NOTIFY_WEBHOOK", manifest.Id, payload: new
            {
                Url = webhook, Event = "workspace_request_pending_approval", SourceJobId = Guid.NewGuid(),
                SiteUrl = manifest.TargetResourceUri, Recipients = approvers, ManifestId = manifest.Id
            }, workloadType: manifest.WorkloadType);
            notificationQueued = true;
        }
        if (template.RequiresApproval && configuration["Notifications:SmtpHost"] is { Length: > 0 }
            && configuration["Notifications:FromAddress"] is { Length: > 0 }
            && configuration["Notifications:SmtpUsername"] is { Length: > 0 }
            && configuration["Notifications:SmtpPassword"] is { Length: > 0 })
        {
            string[] approvers;
            try { approvers = JsonSerializer.Deserialize<string[]>(tenant.DefaultApproversJson) ?? []; }
            catch (JsonException) { approvers = []; }
            var allowed = configuration.GetSection("Notifications:AllowedEmailRecipients").Get<string[]>() ?? [];
            if (approvers.Length > 0 && approvers.All(address => allowed.Contains(address, StringComparer.OrdinalIgnoreCase)))
            {
                var emailJob = scope.Store.Enqueue(tenant.Id, "NOTIFY_EMAIL", manifest.Id, payload: new
                {
                    Recipients = approvers,
                    Subject = "Workspace request requires approval",
                    Body = $"A workspace request for {manifest.ResourceAlias} requires approval. Review it in M365 Orchestrator."
                }, workloadType: manifest.WorkloadType);
                job ??= emailJob;
                notificationQueued = true;
            }
        }
        scope.Db.AuditLogs.Add(new AuditLog
        {
            TenantId = tenant.Id, WorkspaceManifestId = manifest.Id, JobId = job?.Id,
            ActorType = "requester", ActorId = scope.ActorId, Step = "workspace_request",
            Action = template.RequiresApproval ? "pending_approval" : "create", TargetRef = manifest.TargetResourceUri
        });
        await scope.SaveAsync(ct, wake: job is not null);
        return Results.Accepted(value: new { manifest.Id, Status = manifest.ApprovalStatus, JobId = job?.Id,
            ApproverNotificationQueued = notificationQueued });
    }

    private static object[] ReadThemes(string json)
    {
        try
        {
            using var document = JsonDocument.Parse(json);
            return document.RootElement.ValueKind == JsonValueKind.Array
                ? document.RootElement.EnumerateArray().Where(theme => theme.ValueKind == JsonValueKind.Object
                    && theme.TryGetProperty("name", out var name) && name.ValueKind == JsonValueKind.String)
                    .Select(theme => (object)new { name = theme.GetProperty("name").GetString(),
                        isCustom = theme.TryGetProperty("isCustom", out var custom) && custom.ValueKind == JsonValueKind.True }).ToArray()
                : [];
        }
        catch (JsonException) { return []; }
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

    private static async Task<IResult> CreateTemplateAsync(TemplateInput input, PortalScope scope,
        WorkloadRegistry workloads, CancellationToken ct)
    {
        var slug = input.Slug?.Trim().ToLowerInvariant() ?? "";
        if (!Regex.IsMatch(slug, "\\A[a-z0-9]+(?:-[a-z0-9]+)*\\z", RegexOptions.CultureInvariant)
            || input.Name is not { Length: > 0 and <= 120 } || string.IsNullOrWhiteSpace(input.Description)
            || input.Description.Length > 1000 || input.Category is not { Length: > 0 and <= 80 }
            || input.ManifestTemplate.ValueKind != JsonValueKind.Object)
            return Results.BadRequest(new { error = "Provide a lowercase hyphenated slug, name, description, category, and manifest object." });
        var validation = await workloads.Get("sharepoint").ValidateManifestAsync(input.ManifestTemplate, ct);
        if (!validation.IsValid)
            return Results.BadRequest(new { errors = validation.Errors });
        var template = new WorkspaceTemplate
        {
            Slug = slug, Name = input.Name.Trim(), Description = input.Description.Trim(),
            Category = input.Category.Trim(), RequiresApproval = input.RequiresApproval,
            ParameterSchemaJson = input.ParameterSchema.ValueKind == JsonValueKind.Object
                ? input.ParameterSchema.GetRawText() : "{}",
            ManifestTemplateJson = input.ManifestTemplate.GetRawText()
        };
        scope.Db.WorkspaceTemplates.Add(template);
        await scope.SaveAsync(ct);
        return Results.Created($"/api/v1/templates/{template.Id:D}", new { template.Id, template.Slug });
    }

    private static async Task<IResult> QueueHealthAsync(Guid id, PortalScope scope, CancellationToken ct)
    {
        if (!await scope.CanOperateTenantAsync(id, ct)) return Results.NotFound();
        if (!await scope.Tenants.AnyAsync(t => t.Id == id && t.ConsentStatus != "suspended", ct))
            return Results.NotFound();
        var job = scope.Store.Enqueue(id, JobTypes.Onboard);
        scope.Audit(id, "queue_health_check", "create", job.Id);
        await scope.SaveAsync(ct, wake: true);
        return Accepted(job);
    }

    private static async Task<IResult> QueueDriftAsync(Guid id, PortalScope scope, CancellationToken ct)
    {
        if (!await scope.CanOperateTenantAsync(id, ct)) return Results.NotFound();
        if (!await scope.Tenants.AnyAsync(t => t.Id == id && t.ConsentStatus == "active", ct))
            return Results.NotFound();
        var manifests = await scope.Manifests.Where(m => m.TenantId == id && m.ApprovalStatus == "approved").ToListAsync(ct);
        var jobs = manifests.Select(m => scope.Store.Enqueue(id, JobTypes.Drift, m.Id, "plan",
            new ManifestJobInput(m.DesiredHash), m.WorkloadType)).ToArray();
        foreach (var job in jobs)
            scope.Audit(id, "queue_drift_scan", "create", job.Id, job.WorkspaceManifestId);
        await scope.SaveAsync(ct, wake: jobs.Length > 0);
        return Results.Accepted(value: new { jobs = jobs.Select(j => j.Id) });
    }

    private static async Task<IResult> GovernanceReportAsync(Guid id, PortalScope scope, CancellationToken ct)
    {
        var tenant = await scope.Tenants.AsNoTracking().SingleOrDefaultAsync(t => t.Id == id, ct);
        if (tenant is null)
            return Results.NotFound();

        var manifests = await scope.Manifests.AsNoTracking().Where(m => m.TenantId == id)
            .OrderBy(m => m.ResourceAlias).ToListAsync(ct);
        static string E(string? value) => HtmlEncoder.Default.Encode(value ?? "");
        var rows = new StringBuilder();
        foreach (var manifest in manifests)
        {
            var owners = "";
            try
            {
                using var spec = JsonDocument.Parse(manifest.ManifestJson);
                if (spec.RootElement.TryGetProperty("accessControl", out var access)
                    && access.TryGetProperty("owners", out var ownerList) && ownerList.ValueKind == JsonValueKind.Array)
                    owners = string.Join(", ", ownerList.EnumerateArray().Select(o =>
                        o.TryGetProperty("upnOrEntraId", out var identity) ? identity.GetString() : null)
                        .Where(x => !string.IsNullOrWhiteSpace(x))!);
            }
            catch (JsonException) { owners = "Manifest unavailable"; }
            rows.Append("<tr><td><a href=\"").Append(E(manifest.TargetResourceUri)).Append("\">")
                .Append(E(manifest.ResourceAlias)).Append("</a></td><td>").Append(E(manifest.ApprovalStatus))
                .Append("</td><td>").Append(E(manifest.LastDriftStatus)).Append("</td><td>")
                .Append(E(manifest.LifecycleState)).Append("</td><td>").Append(E(owners))
                .Append("</td><td>").Append(E(manifest.AttestationStatus.Replace('_', ' ')))
                .Append("</td><td>").Append(E(manifest.ReviewDueAt?.ToString("u") ?? "Not set"))
                .Append("</td><td>").Append(E(manifest.LastReconciledAt?.ToString("u") ?? "Never"))
                .Append("</td></tr>");
        }
        var html = "<!doctype html><html lang=\"en\"><meta charset=\"utf-8\"><meta name=\"viewport\" content=\"width=device-width\"><title>Governance report</title>"
            + "<style>body{font:16px system-ui,sans-serif;max-width:1200px;margin:2rem auto;padding:0 1rem;color:#17202a}table{border-collapse:collapse;width:100%}th,td{text-align:left;padding:.6rem;border-bottom:1px solid #ccd3da}th{background:#f3f6f8}</style>"
            + "<h1>Governance report</h1><p>" + E(tenant.TenantName) + " · Generated " + E(DateTimeOffset.UtcNow.ToString("u"))
            + "</p><p>Tenant status: " + E(tenant.ConsentStatus) + " · Workspaces: " + manifests.Count
            + "</p><table><thead><tr><th>Workspace</th><th>Approval</th><th>Drift</th><th>Lifecycle</th><th>Owners</th><th>Attestation</th><th>Review due</th><th>Last reconciled</th></tr></thead><tbody>"
            + rows + "</tbody></table></html>";
        return Results.File(Encoding.UTF8.GetBytes(html), "text/html; charset=utf-8",
            $"governance-report-{id:D}.html");
    }

    private static async Task<IResult> GovernancePdfReportAsync(Guid id, PortalScope scope, CancellationToken ct)
    {
        var tenant = await scope.Tenants.AsNoTracking().SingleOrDefaultAsync(t => t.Id == id, ct);
        if (tenant is null) return Results.NotFound();
        var manifests = await scope.Manifests.AsNoTracking().Where(m => m.TenantId == id)
            .OrderBy(m => m.ResourceAlias).ToListAsync(ct);
        var now = DateTimeOffset.UtcNow;
        var lines = new List<string>
        {
            "Tenant: " + tenant.TenantName,
            "Tenant status: " + tenant.ConsentStatus,
            "Report generated: " + now.ToString("u"),
            "Total workspaces: " + manifests.Count,
            "Pending approvals: " + manifests.Count(m => m.ApprovalStatus == "pending_approval"),
            "Drifted workspaces: " + manifests.Count(m => m.LastDriftStatus == "drifted"),
            "Overdue attestations: " + manifests.Count(m => m.AttestationStatus == "overdue"),
            "",
            "Workspace overview"
        };
        lines.AddRange(manifests.Select(m => $"{m.ResourceAlias} | {m.ApprovalStatus} | {m.LastDriftStatus} | {m.LifecycleState} | review {m.ReviewDueAt?.ToString("yyyy-MM-dd") ?? "not set"}"));
        return Results.File(BuildSimplePdf(lines), "application/pdf", $"governance-report-{id:D}.pdf");
    }

    private static byte[] BuildSimplePdf(IEnumerable<string> lines)
    {
        static string PdfText(string value) => new string(value.Select(c => c is >= ' ' and <= '~' ? c : '?').ToArray())
            .Replace("\\", "\\\\", StringComparison.Ordinal).Replace("(", "\\(", StringComparison.Ordinal)
            .Replace(")", "\\)", StringComparison.Ordinal);
        var rows = lines.Take(36).ToArray();
        var content = new StringBuilder("BT /F1 17 Tf 40 750 Td (").Append(PdfText("M365 Orchestrator Governance Report"))
            .Append(") Tj 0 -30 Td /F1 10 Tf ");
        foreach (var row in rows)
            content.Append('(').Append(PdfText(row)).Append(") Tj 0 -17 Td ");
        content.Append("ET");
        var stream = content.ToString();
        var objects = new[]
        {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>",
            "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
            $"<< /Length {Encoding.ASCII.GetByteCount(stream)} >>\nstream\n{stream}\nendstream"
        };
        using var output = new MemoryStream();
        void Write(string value) => output.Write(Encoding.ASCII.GetBytes(value));
        Write("%PDF-1.4\n");
        var offsets = new List<long> { 0 };
        for (var index = 0; index < objects.Length; index++)
        {
            offsets.Add(output.Position);
            Write($"{index + 1} 0 obj\n{objects[index]}\nendobj\n");
        }
        var xref = output.Position;
        Write($"xref\n0 {offsets.Count}\n0000000000 65535 f \n");
        foreach (var offset in offsets.Skip(1)) Write($"{offset:D10} 00000 n \n");
        Write($"trailer\n<< /Size {offsets.Count} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF");
        return output.ToArray();
    }

    private static async Task<IResult> CaptureAsync(Guid id, CaptureInput input, PortalScope scope, WorkloadRegistry workloads, CancellationToken ct)
    {
        if (!await scope.CanOperateTenantAsync(id, ct)) return Results.NotFound();
        var tenant = await scope.Tenants.SingleOrDefaultAsync(t => t.Id == id && t.ConsentStatus == "active", ct);
        if (tenant is null)
            return Results.NotFound();
        var provider = workloads.Get(input.WorkloadType ?? "sharepoint");
        var target = provider.NormalizeCaptureTarget(tenant.ToContext(), input.SiteUrl);
        var job = scope.Store.Enqueue(id, JobTypes.Capture, mode: "plan", payload: new CaptureJobInput(target),
            workloadType: provider.WorkloadType);
        scope.Audit(id, "queue_template_capture", "create", job.Id);
        await scope.SaveAsync(ct, wake: true);
        return Accepted(job);
    }

    private static async Task<IResult> SaveManifestAsync(ManifestInput input, PortalScope scope, WorkloadRegistry workloads,
        CancellationToken ct)
    {
        var tenant = await scope.Tenants.SingleOrDefaultAsync(t => t.Id == input.TenantId && t.ConsentStatus == "active", ct);
        if (tenant is null)
            return Results.NotFound();
        if (!scope.CanOperate(tenant.EntraTenantId)) return Results.NotFound();
        if (input.Spec.ValueKind != JsonValueKind.Object || !input.Spec.TryGetProperty("workloadType", out var type)
            || type.ValueKind != JsonValueKind.String)
            return Results.BadRequest(new { error = "workloadType is required." });
        var hash = ManifestIdentity.Hash(input.Spec);
        var provider = workloads.Get(type.GetString()!);
        var validation = await provider.ValidateManifestAsync(input.Spec, ct);
        if (!validation.IsValid)
            return Results.BadRequest(new { errors = validation.Errors });
        var target = provider.GetManifestTarget(tenant.ToContext(), input.Spec);
        var url = target.ResourceUri;
        var existing = await scope.Manifests.SingleOrDefaultAsync(x => x.TenantId == tenant.Id
            && x.WorkloadType == provider.WorkloadType && x.TargetResourceUri == url, ct);
        var ring = input.Ring ?? existing?.Ring ?? "wave_1";
        if (!Rings.Contains(ring) || (!scope.IsOperator && ring != (existing?.Ring ?? "wave_1")))
            return Results.BadRequest(new { error = "Only operators can change the rollout ring." });
        var manifest = existing ?? new() { TenantId = tenant.Id, WorkloadType = provider.WorkloadType, TargetResourceUri = url };
        if (existing is null)
            scope.Db.Manifests.Add(manifest);
        if (existing is null || manifest.DesiredHash != hash)
        {
            manifest.ApprovalStatus = scope.IsOperator ? "approved" : "pending_approval";
            manifest.LastDriftStatus = "unknown";
            SetLifecycleFields(manifest, input.Spec);
        }
        manifest.Ring = ring;
        manifest.ResourceAlias = target.Alias;
        manifest.ManifestJson = input.Spec.GetRawText();
        manifest.DesiredHash = hash;
        manifest.UpdatedAt = DateTimeOffset.UtcNow;
        scope.Audit(tenant.Id, "save_manifest", existing is null ? "create" : "update", manifestId: manifest.Id, target: url);
        await scope.SaveAsync(ct);
        return Results.Ok(manifest);
    }

    private static async Task<IResult> QueueManifestAsync(Guid id, string mode, PortalScope scope, CancellationToken ct)
    {
        var manifest = await scope.Manifests.SingleOrDefaultAsync(m => m.Id == id, ct);
        if (manifest is null || !await scope.CanOperateTenantAsync(manifest.TenantId, ct))
            return Results.NotFound();
        if (mode == "apply" && manifest.ApprovalStatus != "approved")
            return Results.Conflict(new { error = "Approve the current manifest before reconciliation." });
        var job = scope.Store.Enqueue(manifest.TenantId, JobTypes.Reconcile, id, mode,
            new ManifestJobInput(manifest.DesiredHash), manifest.WorkloadType);
        scope.Audit(job.TenantId, $"queue_{mode}", "create", job.Id, id, manifest.TargetResourceUri);
        await scope.SaveAsync(ct, wake: true);
        return Accepted(job);
    }

    private static async Task<IResult> LifecycleAsync(Guid id, LifecycleInput input, PortalScope scope, WorkloadRegistry workloads, CancellationToken ct)
    {
        var manifest = await scope.Manifests.SingleOrDefaultAsync(m => m.Id == id, ct);
        if (manifest is null || !await scope.CanOperateTenantAsync(manifest.TenantId, ct))
            return Results.NotFound();
        if (input.LockState is not ("Unlock" or "ReadOnly" or "NoAccess"))
            return Results.BadRequest(new { error = "Lock state must be Unlock, ReadOnly or NoAccess." });
        var spec = JsonNode.Parse(manifest.ManifestJson)!.AsObject();
        spec["lifecycle"] = JsonSerializer.SerializeToNode(input, new JsonSerializerOptions(JsonSerializerDefaults.Web));
        var element = JsonSerializer.SerializeToElement(spec);
        var validation = await workloads.Get(manifest.WorkloadType).ValidateManifestAsync(element, ct);
        if (!validation.IsValid)
            return Results.BadRequest(new { errors = validation.Errors });
        var hash = ManifestIdentity.Hash(element);
        if (hash == manifest.DesiredHash)
            return Results.Ok(manifest);
        manifest.ManifestJson = element.GetRawText();
        manifest.DesiredHash = hash;
        manifest.ApprovalStatus = scope.IsOperator ? "approved" : "pending_approval";
        manifest.LastDriftStatus = "unknown";
        manifest.UpdatedAt = DateTimeOffset.UtcNow;
        SetLifecycleFields(manifest, element);
        scope.Audit(manifest.TenantId, "update_lifecycle", "update", manifestId: id, target: manifest.TargetResourceUri);
        await scope.SaveAsync(ct);
        return Results.Ok(manifest);
    }

    private static async Task<IResult> AttestAsync(Guid id, HttpContext http, PortalScope scope,
        IAuthorizationService authorization, IAntiforgery antiforgery, CancellationToken ct)
    {
        try { await antiforgery.ValidateRequestAsync(http); }
        catch (AntiforgeryValidationException)
        {
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        }
        var isOwner = (await authorization.AuthorizeAsync(http.User, EntraWebAuth.Owner)).Succeeded;
        scope.IsOperator = isOwner;
        var manifest = await scope.Manifests.SingleOrDefaultAsync(m => m.Id == id, ct);
        if (manifest is null || !isOwner && !await scope.CanOperateTenantAsync(manifest.TenantId, ct))
            return Results.NotFound();
        if (manifest.ApprovalStatus != "approved" || manifest.LifecycleState == "archived")
            return Results.Conflict(new { error = "Only approved, non-archived workspaces can be attested." });
        var isOperator = isOwner || await scope.CanOperateTenantAsync(manifest.TenantId, ct);
        var isTenantAdmin = (await authorization.AuthorizeAsync(http.User, EntraWebAuth.CustomerAdmin)).Succeeded;
        if (!isOperator && !isTenantAdmin)
        {
            var identity = http.User.FindFirst("preferred_username")?.Value ?? http.User.FindFirst("email")?.Value;
            var objectId = Guid.TryParse(http.User.FindFirst("oid")?.Value, out var parsedObjectId)
                ? parsedObjectId : (Guid?)null;
            if (string.IsNullOrWhiteSpace(identity))
                return Results.Forbid();
            try
            {
                using var document = JsonDocument.Parse(manifest.ManifestJson);
                var owners = document.RootElement.GetProperty("accessControl").GetProperty("owners");
                if (owners.ValueKind != JsonValueKind.Array || !owners.EnumerateArray().Any(owner =>
                    owner.TryGetProperty("upnOrEntraId", out var upn) && upn.ValueKind == JsonValueKind.String
                    && (string.Equals(upn.GetString(), identity, StringComparison.OrdinalIgnoreCase)
                        || objectId is Guid oid && Guid.TryParse(upn.GetString(), out var ownerId) && ownerId == oid)))
                    return Results.Forbid();
            }
            catch (Exception ex) when (ex is JsonException or KeyNotFoundException or InvalidOperationException)
            {
                return Results.Conflict(new { error = "Workspace owners could not be verified." });
            }
        }
        var spec = JsonNode.Parse(manifest.ManifestJson)!.AsObject();
        if (spec["lifecycle"] is not JsonObject lifecycle)
            return Results.Conflict(new { error = "This workspace has no lifecycle review policy." });
        var template = manifest.TemplateId is Guid templateId
            ? await scope.Db.WorkspaceTemplates.AsNoTracking().SingleOrDefaultAsync(t => t.Id == templateId, ct)
            : null;
        var dueAt = DateTimeOffset.UtcNow.AddDays(template is null ? 180 : WorkspaceTemplates.ReviewDays(template));
        lifecycle["reviewDueAt"] = dueAt;
        var wasAutoLocked = manifest.AttestationStatus == "overdue" && manifest.LifecycleState == "read_only"
            && lifecycle["lockState"]?.GetValue<string>() == "ReadOnly"
            && lifecycle["archiveOnExpiry"]?.GetValue<bool>() != true;
        if (wasAutoLocked)
            lifecycle["lockState"] = "Unlock";
        using var updated = JsonDocument.Parse(spec.ToJsonString());
        manifest.ManifestJson = updated.RootElement.GetRawText();
        manifest.DesiredHash = ManifestIdentity.Hash(updated.RootElement);
        manifest.ReviewDueAt = dueAt;
        manifest.AttestationStatus = "valid";
        manifest.LastAttestedAt = DateTimeOffset.UtcNow;
        manifest.LastDriftStatus = "unknown";
        manifest.UpdatedAt = manifest.LastAttestedAt.Value;
        if (wasAutoLocked)
            manifest.LifecycleState = "active";
        var job = scope.Store.Enqueue(manifest.TenantId, JobTypes.Reconcile, manifest.Id,
            payload: new ManifestJobInput(manifest.DesiredHash), workloadType: manifest.WorkloadType);
        scope.Audit(manifest.TenantId, "owner_attestation", "attest", manifestId: manifest.Id,
            target: manifest.TargetResourceUri);
        await scope.SaveAsync(ct, wake: true);
        return Results.Accepted($"/api/v1/jobs/{job.Id}", new
        { manifest.Id, manifest.AttestationStatus, manifest.LastAttestedAt, ReviewDueAt = dueAt, JobId = job.Id });
    }

    private static async Task<IResult> ApproveManifestAsync(Guid id, ApprovalInput input, PortalScope scope, CancellationToken ct)
    {
        var manifest = await scope.Manifests.SingleOrDefaultAsync(m => m.Id == id, ct);
        if (manifest is null || !await scope.CanApproveTenantAsync(manifest.TenantId, ct))
            return Results.NotFound();
        if (input.DesiredHash != manifest.DesiredHash)
            return Results.Conflict(new { error = "The manifest has changed. Review the latest revision first." });
        manifest.ApprovalStatus = input.Approve ? "approved" : "rejected";
        manifest.UpdatedAt = DateTimeOffset.UtcNow;
        scope.Audit(manifest.TenantId, input.Approve ? "approve_manifest" : "reject_manifest", "update",
            manifestId: id, target: manifest.TargetResourceUri);
        await scope.SaveAsync(ct);
        return Results.Ok(manifest);
    }

    private static async Task<IResult> UploadAsync(HttpRequest request, SppkgStore packageStore,
        PortalScope scope, Guid? tenantId, CancellationToken ct)
    {
        if (!string.Equals(request.ContentType, "application/octet-stream", StringComparison.OrdinalIgnoreCase))
            return Results.BadRequest(new { error = "Send the .sppkg file as application/octet-stream." });
        if (tenantId is not Guid auditTenant || !await scope.Tenants.AnyAsync(t => t.Id == auditTenant, ct))
            return Results.BadRequest(new { error = "Select a tenant for the audit record." });
        var artifact = await packageStore.StoreAsync(request.Body, ct);
        var existing = await scope.Db.Packages.SingleOrDefaultAsync(p => p.WorkloadType == "sharepoint"
            && p.SolutionId == artifact.SolutionId && p.Version == artifact.Version, ct);
        if (existing is not null)
            return existing.Sha256 == artifact.Sha256 ? Results.Ok(existing)
                : Results.Conflict(new { error = "This solution version already exists with a different SHA-256." });

        var package = new Package
        {
            Name = artifact.Name, SolutionId = artifact.SolutionId, Version = artifact.Version, Sha256 = artifact.Sha256,
            StoragePath = artifact.StoragePath, SkipFeatureDeployment = artifact.SkipFeatureDeployment,
            PermissionRequestsJson = JsonSerializer.Serialize(artifact.PermissionRequests), RequiresApproval = artifact.RequiresApproval
        };
        scope.Db.Packages.Add(package);
        scope.Audit(auditTenant, "upload_package", "create", target: package.Id.ToString("D"));
        await scope.SaveAsync(ct);
        return Results.Ok(package);
    }

    private static async Task<IResult> ApprovePackageAsync(Guid id, TenantInput input, PortalScope scope, CancellationToken ct)
    {
        var package = await scope.Db.Packages.SingleOrDefaultAsync(p => p.Id == id, ct);
        if (package is null || !await scope.Tenants.AnyAsync(t => t.Id == input.TenantId, ct))
            return Results.NotFound();
        package.ApprovedAt = DateTimeOffset.UtcNow;
        package.ApprovedBy = scope.ActorId;
        scope.Audit(input.TenantId, "approve_package", "update", target: id.ToString("D"));
        await scope.SaveAsync(ct);
        return Results.Ok(new { package.Id, package.ApprovedAt });
    }

    private static async Task<IResult> DeployAsync(Guid id, TenantInput input, PortalScope scope, CancellationToken ct)
    {
        if (!await scope.Tenants.AnyAsync(t => t.Id == input.TenantId && t.ConsentStatus == "active", ct)
            || !await scope.Db.Packages.AnyAsync(p => p.Id == id, ct))
            return Results.NotFound();
        var job = scope.Store.Enqueue(input.TenantId, JobTypes.Deploy, payload: new PackageJobInput(id));
        scope.Audit(job.TenantId, "queue_package_deployment", "create", job.Id, target: id.ToString("D"));
        await scope.SaveAsync(ct, wake: true);
        return Accepted(job);
    }

    private static async Task<IResult> RolloutAsync(RolloutInput input, PortalScope scope, CancellationToken ct)
    {
        var package = await scope.Db.Packages.SingleOrDefaultAsync(p => p.Id == input.PackageId, ct);
        if (package is null)
            return Results.NotFound();
        if (package.RequiresApproval && package.ApprovedAt is null)
            return Results.Conflict(new { error = "Approve the package permission requests before starting a rollout." });
        var threshold = input.FailureThreshold ?? 0.1;
        if (!double.IsFinite(threshold) || threshold < 0 || threshold >= 1)
            return Results.BadRequest(new { error = "Failure threshold must be between 0 (inclusive) and 1 (exclusive)." });

        var candidates = await scope.Manifests.Where(m => m.ApprovalStatus == "approved"
            && m.WorkloadType == package.WorkloadType && scope.Tenants.Any(t => t.Id == m.TenantId && t.ConsentStatus == "active"))
            .Select(m => new { m.TenantId, m.Ring }).Distinct().ToListAsync(ct);
        var used = new HashSet<Guid>();
        var targets = Rings.Select(r => candidates.Where(m => m.Ring == r).Select(m => m.TenantId)
            .Order().Where(used.Add).ToArray()).ToArray();
        if (targets[0].Length == 0)
            return Results.Conflict(new { error = "An approved canary workspace in an active tenant is required." });
        var job = scope.Store.Enqueue(targets[0][0], JobTypes.Rollout,
            payload: new RolloutJobInput(package.Id, targets, threshold));
        scope.Audit(job.TenantId, "queue_rollout", "create", job.Id, target: package.Id.ToString("D"));
        await scope.SaveAsync(ct, wake: true);
        return Accepted(job);
    }

    private static async Task<IResult> RetryAsync(Guid id, PortalScope scope, CancellationToken ct)
    {
        var job = await scope.Jobs.AsNoTracking().SingleOrDefaultAsync(j => j.Id == id, ct);
        if (job is null || !await scope.CanOperateTenantAsync(job.TenantId, ct))
            return Results.NotFound();
        await using var tx = await scope.Db.Database.BeginTransactionAsync(ct);
        var count = await scope.Db.Database.ExecuteSqlInterpolatedAsync($"""
            UPDATE jobs SET status = 'queued', attempts = 0, run_after = now(), last_error = NULL, updated_at = now()
             WHERE id = {id} AND status = ANY({RetryableStatuses})
            """, ct);
        if (count == 0)
            return Results.Conflict(new { error = "Only failed or dead-lettered jobs can be retried." });
        scope.Audit(job.TenantId, "retry_job", "update", id, job.WorkspaceManifestId);
        await scope.SaveAsync(ct);
        await tx.CommitAsync(ct);
        await scope.WakeAsync();
        return Accepted(job);
    }

    private static async Task<IResult> AuditExportAsync(Guid id, DateTimeOffset? from, DateTimeOffset? to,
        HttpContext http, PortalScope scope, CancellationToken ct)
    {
        if (from is null || to is null || from >= to)
            return Results.BadRequest(new { error = "Provide a start time before the end time; the range includes start and excludes end." });
        var start = from.Value;
        var end = to.Value;
        var tenant = await scope.Tenants.AsNoTracking().Where(t => t.Id == id)
            .Select(t => new { t.Id, t.EntraTenantId, t.TenantName }).SingleOrDefaultAsync(ct);
        if (tenant is null) return Results.NotFound();
        var logs = await scope.Db.AuditLogs.AsNoTracking().Where(a => a.TenantId == tenant.Id
                && a.CreatedAt >= start && a.CreatedAt < end)
            .OrderBy(a => a.CreatedAt).ThenBy(a => a.Id)
            .Select(a => new { a.Id, a.JobId, a.WorkspaceManifestId, a.WorkloadType, a.ActorType, a.ActorId,
                a.Step, a.Action, a.TargetRef, a.SpRequestGuid, a.DiffJson, a.CreatedAt })
            .ToListAsync(ct);
        var csv = new StringBuilder("created_at,tenant_id,tenant_name,job_id,workspace_manifest_id,workload_type,actor_type,actor_id,step,action,target_ref,sharepoint_request_id,diff_json\r\n");
        foreach (var log in logs)
        {
            csv.Append(Csv(log.CreatedAt.ToUniversalTime().ToString("O", System.Globalization.CultureInfo.InvariantCulture)))
                .Append(',').Append(Csv(tenant.EntraTenantId.ToString("D")))
                .Append(',').Append(Csv(tenant.TenantName))
                .Append(',').Append(Csv(log.JobId?.ToString("D")))
                .Append(',').Append(Csv(log.WorkspaceManifestId?.ToString("D")))
                .Append(',').Append(Csv(log.WorkloadType))
                .Append(',').Append(Csv(log.ActorType))
                .Append(',').Append(Csv(log.ActorId))
                .Append(',').Append(Csv(log.Step))
                .Append(',').Append(Csv(log.Action))
                .Append(',').Append(Csv(log.TargetRef))
                .Append(',').Append(Csv(log.SpRequestGuid))
                .Append(',').Append(Csv(log.DiffJson))
                .Append("\r\n");
        }
        var filename = $"m365-audit-{tenant.EntraTenantId:N}-{start:yyyyMMdd}-{end:yyyyMMdd}.csv";
        http.Response.Headers.CacheControl = "no-store";
        http.Response.Headers["X-Content-Type-Options"] = "nosniff";
        return Results.File(Encoding.UTF8.GetBytes(csv.ToString()), "text/csv; charset=utf-8", filename);
    }

    private static string Csv(string? value)
    {
        var text = value ?? "";
        if (text.TrimStart() is { Length: > 0 } trimmed && trimmed[0] is '=' or '+' or '-' or '@')
            text = "'" + text;
        return "\"" + text.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";
    }

    private static void SetLifecycleFields(WorkspaceManifest manifest, JsonElement spec)
    {
        if (!spec.TryGetProperty("lifecycle", out var lifecycle) || lifecycle.ValueKind != JsonValueKind.Object)
        {
            manifest.ReviewDueAt = null;
            manifest.LifecycleState = "active";
            return;
        }
        manifest.ReviewDueAt = lifecycle.TryGetProperty("reviewDueAt", out var due)
            && due.ValueKind == JsonValueKind.String && due.TryGetDateTimeOffset(out var date) ? date.ToUniversalTime() : null;
        manifest.LifecycleState = lifecycle.TryGetProperty("lockState", out var state) && state.ValueKind == JsonValueKind.String
            ? state.GetString() switch
        {
            "ReadOnly" => "read_only",
            "NoAccess" => "no_access",
            _ => "active"
        } : "active";
    }

    private static IResult Accepted(Job job) => Results.Accepted($"/api/v1/jobs/{job.Id}", new { job.Id, Status = "queued" });

    private sealed record TenantInput(Guid TenantId);
    private sealed record TemplateInput(string Slug, string Name, string Description, string Category,
        bool RequiresApproval, JsonElement ParameterSchema, JsonElement ManifestTemplate);
    private sealed record CaptureInput(string SiteUrl, string? WorkloadType);
    private sealed record SettingInput(JsonElement Value);
    private sealed record ApproversInput(string[]? Emails);
    private sealed record ManifestInput(Guid TenantId, JsonElement Spec, string? Ring);
    private sealed record LifecycleInput(string LockState, DateTimeOffset? ReviewDueAt, bool ArchiveOnExpiry = false);
    private sealed record ApprovalInput(string DesiredHash, bool Approve);
    private sealed record RolloutInput(Guid PackageId, double? FailureThreshold);
}

internal sealed class PortalScope(OrchestratorDb db, OrchestratorStore store, IHttpContextAccessor http,
    IConnectionMultiplexer redis, IOptionsMonitor<OperatorAuthOptions> operatorAuthOptions)
{
    private ClaimsPrincipal User => http.HttpContext!.User;
    public bool IsOperator { get; set; }
    public string? ActorId => User.FindFirstValue("oid");
    public Guid? CallerTenantId => EntraWebAuth.GetTenantId(User);
    public bool CanOperate(Guid managedTenantId) => IsOperator
        || EntraWebAuth.HasTenantGrant(operatorAuthOptions.CurrentValue, User, managedTenantId, EntraWebAuth.TenantOperator);
    public bool CanApprove(Guid managedTenantId) => IsOperator
        || EntraWebAuth.HasTenantGrant(operatorAuthOptions.CurrentValue, User, managedTenantId, EntraWebAuth.TenantApprover);
    public async Task<bool> CanOperateTenantAsync(Guid tenantId, CancellationToken ct)
    {
        if (IsOperator) return await db.Tenants.AnyAsync(t => t.Id == tenantId, ct);
        var managedId = await Tenants.AsNoTracking().Where(t => t.Id == tenantId)
            .Select(t => (Guid?)t.EntraTenantId).SingleOrDefaultAsync(ct);
        return managedId is Guid id && EntraWebAuth.HasTenantGrant(operatorAuthOptions.CurrentValue, User, id, EntraWebAuth.TenantOperator);
    }
    public async Task<bool> CanApproveTenantAsync(Guid tenantId, CancellationToken ct)
    {
        if (IsOperator) return await db.Tenants.AnyAsync(t => t.Id == tenantId, ct);
        var managedId = await Tenants.AsNoTracking().Where(t => t.Id == tenantId)
            .Select(t => (Guid?)t.EntraTenantId).SingleOrDefaultAsync(ct);
        return managedId is Guid id && EntraWebAuth.HasTenantGrant(operatorAuthOptions.CurrentValue, User, id, EntraWebAuth.TenantApprover);
    }
    public OrchestratorDb Db => db;
    public OrchestratorStore Store => store;
    public IQueryable<Tenant> Tenants
    {
        get
        {
            if (IsOperator) return db.Tenants;
            var managedTenantIds = EntraWebAuth.GetManagedTenantIds(operatorAuthOptions.CurrentValue, User).ToArray();
            if (EntraWebAuth.IsCustomerAdminPrincipal(User) && CallerTenantId is Guid callerTenantId)
                managedTenantIds = [.. managedTenantIds, callerTenantId];
            return db.Tenants.Where(t => managedTenantIds.Contains(t.EntraTenantId));
        }
    }
    public IQueryable<WorkspaceManifest> Manifests => from manifest in db.Manifests
        join tenant in Tenants on manifest.TenantId equals tenant.Id
        select manifest;
    public IQueryable<WorkspaceTemplate> Templates
    {
        get
        {
            var templates = db.WorkspaceTemplates.Where(t => t.IsEnabled);
            if (IsOperator)
                return templates;
            return templates.Where(t => t.TenantId == null || Tenants.Any(tenant => tenant.Id == t.TenantId));
        }
    }
    public IQueryable<Job> Jobs
    {
        get
        {
            var jobs = from job in db.Jobs join tenant in Tenants on job.TenantId equals tenant.Id select job;
            return IsOperator ? jobs : jobs.Where(j => j.JobType != JobTypes.Rollout && j.JobType != JobTypes.Deploy);
        }
    }

    public IQueryable<AuditLog> AuditLogs
    {
        get
        {
            var logs = from audit in db.AuditLogs join tenant in Tenants on audit.TenantId equals tenant.Id select audit;
            if (IsOperator)
                return logs;
            var jobs = Jobs;
            return logs.Where(a => a.Step != "upload_package" && a.Step != "approve_package"
                && (a.JobId == null || jobs.Any(j => j.Id == a.JobId)));
        }
    }

    public void Audit(Guid tenantId, string step, string action, Guid? jobId = null,
        Guid? manifestId = null, string? target = null) => db.AuditLogs.Add(new()
    {
        TenantId = tenantId, JobId = jobId, WorkspaceManifestId = manifestId,
        ActorType = IsOperator || User.IsInRole(EntraWebAuth.TenantViewer)
            || User.IsInRole(EntraWebAuth.TenantOperator) || User.IsInRole(EntraWebAuth.TenantApprover)
            ? "operator" : "customer_admin",
        ActorId = ActorId,
        Step = step, Action = action, TargetRef = target
    });

    public async Task SaveAsync(CancellationToken ct, bool wake = false)
    {
        await db.SaveChangesAsync(ct);
        if (wake)
            await WakeAsync();
    }

    public async Task WakeAsync()
    {
        try { await redis.GetSubscriber().PublishAsync(RedisJobLocks.Wakeup, "queued"); }
        catch (RedisException) { /* PostgreSQL polling remains active. */ }
    }
}
