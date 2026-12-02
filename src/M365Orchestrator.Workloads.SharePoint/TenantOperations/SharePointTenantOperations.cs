using System.Globalization;
using System.Net;
using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using M365Orchestrator.Domain;
using PnP.Core;
using PnP.Core.Admin.Model.SharePoint;
using PnP.Core.Services;

namespace M365Orchestrator.Workloads.SharePoint.TenantOperations;

public sealed record GrantedScope(string Resource, string Scope);

public sealed record TenantDiscovery(string TenantName, string DefaultDomain, string SpoRootUrl, string SpoAdminUrl,
    string AppCatalogUrl, IReadOnlyList<GrantedScope> GrantedScopes, JsonElement DiscoveredThemes);

public sealed class SharePointTenantOperations(HttpClient http, IEntraTokens tokens, SppkgStore packages, Guid clientId,
    SharePointContexts contexts)
{
    private static readonly Uri Graph = new("https://graph.microsoft.com/");
    private const string SharePointAppId = "00000003-0000-0ff1-ce00-000000000000";
    private const string GraphName = "Microsoft Graph";
    private const string SharePointName = "Office 365 SharePoint Online";

    public async Task<TenantDiscovery> OnboardAsync(Guid entraTenantId, string? adminUrlOverride, CancellationToken ct)
    {
        if (entraTenantId == Guid.Empty || clientId == Guid.Empty)
            throw new ArgumentException("Onboarding requires the Entra tenant and application IDs.");
        var graphToken = await tokens.GetAsync(entraTenantId, Graph.GetLeftPart(UriPartial.Authority), ct);
        var organizations = await GraphAsync("v1.0/organization?$select=id,displayName,verifiedDomains", graphToken, ct);
        var organization = organizations.GetProperty("value").EnumerateArray()
            .SingleOrDefault(item => item.GetProperty("id").GetGuid() == entraTenantId);
        if (organization.ValueKind == JsonValueKind.Undefined)
            throw new WorkloadHttpException("The Microsoft Graph organization does not match the enrolled tenant.", HttpStatusCode.Forbidden);
        var defaultDomain = organization.GetProperty("verifiedDomains").EnumerateArray()
            .Single(domain => domain.GetProperty("isDefault").GetBoolean()).GetProperty("name").GetString()!;

        var grants = await ReadGrantsAsync(graphToken, ct);
        RequireGrant(grants, GraphName, "Directory.Read.All");
        RequireGrant(grants, GraphName, "Sites.FullControl.All");
        RequireGrant(grants, SharePointName, "Sites.FullControl.All");
        RequireGrant(grants, SharePointName, "SharePointTenantSettings.ReadWrite.All");
        var rootDocument = await GraphAsync("v1.0/sites/root?$select=webUrl", graphToken, ct);
        var root = SharePointContexts.Parse(rootDocument.GetProperty("webUrl").GetString()!);
        var admin = await ResolveAdminAsync(root, adminUrlOverride, graphToken, ct);
        var tenant = new TenantContext(Guid.Empty, entraTenantId, root.AbsoluteUri, admin.AbsoluteUri);

        try
        {
            using (var adminContext = await contexts.OpenAsync(tenant, admin, ct))
                await adminContext.Web.GetAsync(web => web.Id);

            using var rootContext = await contexts.OpenAsync(tenant, root, ct);
            var manager = rootContext.GetTenantAppManager();
            var catalog = await manager.GetTenantAppCatalogUriAsync();
            if (catalog == null)
            {
                ct.ThrowIfCancellationRequested();
                await manager.EnsureTenantAppCatalogAsync();
                for (var attempt = 0; attempt < 6 && catalog == null; attempt++)
                {
                    await Task.Delay(TimeSpan.FromSeconds(5), ct);
                    catalog = await manager.GetTenantAppCatalogUriAsync();
                }
            }

            if (catalog == null)
                throw new WorkloadHttpException("The tenant App Catalog is still provisioning.", HttpStatusCode.ServiceUnavailable);
            catalog = SharePointContexts.TenantSite(tenant, catalog.AbsoluteUri);
            var themes = await rootContext.Web.GetBrandingManager().GetAvailableThemesAsync();
            return new TenantDiscovery(organization.GetProperty("displayName").GetString()!, defaultDomain,
                root.AbsoluteUri, admin.AbsoluteUri, catalog.AbsoluteUri, grants,
                JsonSerializer.SerializeToElement(themes.Select(theme => new { name = theme.Name, isCustom = theme.IsCustomTheme })));
        }
        catch (ServiceException e) when (e.Error is ServiceError { HttpResponseCode: > 0 })
        {
            throw TranslateSharePointError(e, "onboarding");
        }
    }

    public async Task<Change> DeployAsync(TenantContext tenant, PackageArtifact package, bool approved, CancellationToken ct)
    {
        var (actual, content) = await packages.ReadVerifiedAsync(package, ct);
        var target = package.SolutionId.ToString();
        if ((package.RequiresApproval || actual.RequiresApproval) && !approved)
            return new Change("package_deployment", "skip", target, JsonSerializer.SerializeToElement(new { reason = "awaiting_approval" }));

        var catalog = SharePointContexts.TenantSite(tenant,
            tenant.AppCatalogUrl ?? throw new InvalidOperationException("Discover the tenant App Catalog before deploying packages."));
        var requestedVersion = Version.Parse(actual.Version);
        try
        {
            using var context = await contexts.OpenAsync(tenant, catalog, ct);
            var manager = context.GetTenantAppManager();
            var app = (await manager.GetAvailableAsync()).SingleOrDefault(app => app.ProductId == actual.SolutionId);
            var isNew = app == null;
            Guid catalogItemId;
            if (app == null)
            {
                ct.ThrowIfCancellationRequested();
                catalogItemId = (await manager.AddAsync(content, $"{actual.SolutionId:N}.sppkg", overwrite: false)).Id;
            }
            else
            {
                var catalogVersion = app.AppCatalogVersion ??
                    throw new InvalidDataException("The existing App Catalog entry has no valid version.");
                if (catalogVersion > requestedVersion)
                    throw new InvalidDataException("Deploying this package would downgrade the App Catalog version.");

                var file = await context.Web.GetFileByIdAsync(app.Id, file => file.Name, file => file.Length);
                if (catalogVersion == requestedVersion)
                {
                    if (file.Length != content.LongLength)
                        throw new InvalidDataException("The App Catalog already contains different content at this package version.");
                    await using var existing = await file.GetContentAsync(streamContent: true);
                    var existingHash = Convert.ToHexStringLower(await SHA256.HashDataAsync(existing, ct));
                    if (existingHash != actual.Sha256)
                        throw new InvalidDataException("The App Catalog already contains different content at this package version.");

                    if (Ready(app, requestedVersion, actual.SkipFeatureDeployment))
                        return DeploymentChange("noop", actual);
                    catalogItemId = app.Id;
                }
                else
                {
                    if (!Regex.IsMatch(file.Name, @"\A[A-Za-z0-9_. -]{1,240}\.sppkg\z", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                        throw new InvalidDataException("The existing catalog filename is outside the supported overwrite format.");
                    ct.ThrowIfCancellationRequested();
                    catalogItemId = (await manager.AddAsync(content, file.Name, overwrite: true)).Id;
                }
            }

            ct.ThrowIfCancellationRequested();
            if (!await manager.DeployAsync(catalogItemId, actual.SkipFeatureDeployment))
                throw new WorkloadHttpException("SharePoint did not confirm App Catalog deployment.", HttpStatusCode.ServiceUnavailable);
            for (var attempt = 0; attempt < 8; attempt++)
            {
                ct.ThrowIfCancellationRequested();
                app = await manager.GetAvailableAsync(catalogItemId);
                if (app?.ProductId == actual.SolutionId && Ready(app, requestedVersion, actual.SkipFeatureDeployment))
                    return DeploymentChange(isNew ? "create" : "update", actual);
                if (app is { IsValidAppPackage: false } && !string.IsNullOrEmpty(app.ErrorMessage))
                    throw new InvalidDataException("SharePoint reported that the uploaded App Catalog package is invalid.");
                await Task.Delay(TimeSpan.FromSeconds(5), ct);
            }
            throw new WorkloadHttpException("The package is still propagating through the App Catalog.", HttpStatusCode.ServiceUnavailable);
        }
        catch (ServiceException e) when (e.Error is ServiceError { HttpResponseCode: > 0 })
        {
            throw TranslateSharePointError(e, "package deployment");
        }
    }

    private async Task<Uri> ResolveAdminAsync(Uri root, string? adminUrlOverride, string graphToken, CancellationToken ct)
    {
        var tenantLabel = root.Host[..^".sharepoint.com".Length];
        var defaultAdmin = new Uri($"https://{tenantLabel}-admin.sharepoint.com/");
        if (string.IsNullOrWhiteSpace(adminUrlOverride))
            return defaultAdmin;

        var admin = SharePointContexts.Parse(adminUrlOverride);
        const string suffix = "-admin.sharepoint.com";
        if (admin.AbsolutePath != "/" || !admin.Host.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("The override must be a SharePoint Online admin-center URL.");
        if (admin != defaultAdmin)
        {
            var geoHost = admin.Host[..^suffix.Length] + ".sharepoint.com";
            var geoRoot = await GraphAsync($"v1.0/sites/{geoHost}:/?$select=webUrl", graphToken, ct);
            if (SharePointContexts.Parse(geoRoot.GetProperty("webUrl").GetString()!).Host != geoHost)
                throw new ArgumentException("The admin center override is outside the enrolled tenant's SharePoint hosts.");
        }
        return admin;
    }

    private async Task<IReadOnlyList<GrantedScope>> ReadGrantsAsync(string token, CancellationToken ct)
    {
        var assignments = new Dictionary<Guid, HashSet<Guid>>();
        string? page = $"v1.0/servicePrincipals(appId='{clientId:D}')/appRoleAssignments?$select=resourceId,appRoleId";
        for (var count = 0; page != null && count < 100; count++)
        {
            var response = await GraphAsync(page, token, ct);
            foreach (var assignment in response.GetProperty("value").EnumerateArray())
            {
                var resourceId = assignment.GetProperty("resourceId").GetGuid();
                if (!assignments.TryGetValue(resourceId, out var roles))
                    assignments.Add(resourceId, roles = []);
                roles.Add(assignment.GetProperty("appRoleId").GetGuid());
            }
            page = response.TryGetProperty("@odata.nextLink", out var next) ? next.GetString() : null;
        }
        if (page != null)
            throw new InvalidDataException("Microsoft Graph returned too many app role assignment pages.");

        var grants = new List<GrantedScope>();
        foreach (var (resourceId, roleIds) in assignments)
        {
            var principal = await GraphAsync($"v1.0/servicePrincipals/{resourceId:D}?$select=appId,displayName,appRoles", token, ct);
            var appId = principal.GetProperty("appId").GetString();
            var resource = appId switch
            {
                SppkgStore.GraphAppId => GraphName,
                SharePointAppId => SharePointName,
                _ => $"{principal.GetProperty("displayName").GetString()} ({appId})"
            };
            foreach (var role in principal.GetProperty("appRoles").EnumerateArray())
            {
                if (role.GetProperty("isEnabled").GetBoolean() &&
                    role.GetProperty("allowedMemberTypes").EnumerateArray().Any(type => type.GetString() == "Application") &&
                    roleIds.Contains(role.GetProperty("id").GetGuid()) &&
                    role.TryGetProperty("value", out var value) && value.GetString() is { Length: > 0 } scope)
                    grants.Add(new GrantedScope(resource, scope));
            }
        }
        return grants.OrderBy(grant => grant.Resource, StringComparer.Ordinal).ThenBy(grant => grant.Scope, StringComparer.Ordinal).ToArray();
    }

    private async Task<JsonElement> GraphAsync(string relativeOrPageUrl, string token, CancellationToken ct)
    {
        var destination = new Uri(Graph, relativeOrPageUrl);
        if (destination.GetLeftPart(UriPartial.Authority) != Graph.GetLeftPart(UriPartial.Authority) ||
            destination.UserInfo.Length != 0 || !destination.AbsolutePath.StartsWith("/v1.0/", StringComparison.Ordinal))
            throw new InvalidDataException("Microsoft Graph returned an invalid continuation URL.");
        using var request = new HttpRequestMessage(HttpMethod.Get, destination);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        using var response = await http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, ct);
        if (!response.IsSuccessStatusCode)
        {
            var retry = response.Headers.RetryAfter;
            var delay = retry?.Delta ?? (retry?.Date is { } date ? date - DateTimeOffset.UtcNow : null);
            var requestId = response.Headers.TryGetValues("request-id", out var ids) ? ids.FirstOrDefault() : null;
            var message = response.StatusCode is HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden
                ? "Microsoft Graph rejected tenant discovery. Check Entra application permissions and tenant admin consent."
                : $"Microsoft Graph tenant discovery returned HTTP {(int)response.StatusCode}.";
            throw new WorkloadHttpException(message, response.StatusCode, delay, requestId);
        }

        await using var stream = await response.Content.ReadAsStreamAsync(ct);
        using var body = await JsonDocument.ParseAsync(stream, cancellationToken: ct);
        return body.RootElement.Clone();
    }

    private static void RequireGrant(IReadOnlyList<GrantedScope> grants, string resource, string permission)
    {
        if (!grants.Any(grant => grant.Resource == resource && grant.Scope == permission))
            throw new WorkloadHttpException($"Tenant admin consent is missing {resource} application permission {permission}.", HttpStatusCode.Forbidden);
    }

    private static bool Ready(ITenantApp app, Version version, bool skipFeatureDeployment) =>
        app.AppCatalogVersion == version && app.IsValidAppPackage && app.IsEnabled &&
        app.CurrentVersionDeployed && app.SkipDeploymentFeature == skipFeatureDeployment;

    private static Change DeploymentChange(string action, PackageArtifact package) =>
        new("package_deployment", action, package.SolutionId.ToString(), JsonSerializer.SerializeToElement(new
        {
            package.Version, package.Sha256, package.SkipFeatureDeployment
        }));

    private static WorkloadHttpException TranslateSharePointError(ServiceException exception, string operation)
    {
        var error = (ServiceError)exception.Error;
        var status = (HttpStatusCode)error.HttpResponseCode;
        var retryHeader = error.AdditionalData?.FirstOrDefault(header =>
            header.Key.Equals("Retry-After", StringComparison.OrdinalIgnoreCase)).Value?.ToString();
        TimeSpan? retry = null;
        if (RetryConditionHeaderValue.TryParse(retryHeader, out var value))
            retry = value.Delta ?? (value.Date is { } date ? date - DateTimeOffset.UtcNow : null);
        var message = status is HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden
            ? "SharePoint denied the Entra certificate-based application. Check SharePoint Sites.FullControl.All and SharePointTenantSettings.ReadWrite.All admin consent, the certificate, and tenant access policies."
            : $"SharePoint {operation} returned HTTP {error.HttpResponseCode.ToString(CultureInfo.InvariantCulture)}.";
        return new WorkloadHttpException(message, status, retry, error.ClientRequestId);
    }
}
