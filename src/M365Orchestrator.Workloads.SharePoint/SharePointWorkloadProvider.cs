using System.Net;
using System.Net.Http.Headers;
using System.Text.Json;
using System.Text.RegularExpressions;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using PnP.Core;
using PnP.Core.Admin.Model.SharePoint;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;

namespace M365Orchestrator.Workloads.SharePoint;

public sealed partial class SharePointWorkloadProvider(SharePointContexts contexts, OrchestratorDb db) : IM365WorkloadProvider
{
    public string WorkloadType => "sharepoint";

    public IReadOnlyList<string> RequiredPermissions { get; } =
        ["SharePoint:Sites.FullControl.All", "SharePoint:SharePointTenantSettings.ReadWrite.All",
         "Graph:Sites.FullControl.All", "Graph:Directory.Read.All"];

    public Task<ValidationResult> ValidateManifestAsync(JsonElement spec, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        try { return Task.FromResult(new ValidationResult(SharePointManifest.Parse(spec).Validate())); }
        catch (JsonException ex)
        {
            return Task.FromResult(new ValidationResult([$"Invalid SharePoint manifest at {ex.Path ?? "$"}."]));
        }
    }

    public ManifestTarget GetManifestTarget(TenantContext tenant, JsonElement validatedSpec)
    {
        var manifest = SharePointManifest.Parse(validatedSpec);
        var target = SharePointContexts.TenantSite(tenant, manifest.SiteUrl);
        return new(target.AbsoluteUri.TrimEnd('/').ToLowerInvariant(), manifest.SiteAlias);
    }

    public string NormalizeCaptureTarget(TenantContext tenant, string targetResourceUri) =>
        SharePointContexts.TenantSite(tenant, targetResourceUri).AbsoluteUri;

    public async Task<PlanResult> PlanAsync(TenantContext tenant, WorkspaceManifest manifest, CancellationToken ct)
    {
        var changes = await InvokeAsync(() => ReconcileAsync(tenant, manifest, false, [], ct));
        return new(changes, InspectionComplete(changes));
    }

    public async Task<ApplyResult> ApplyAsync(TenantContext tenant, WorkspaceManifest manifest, CancellationToken ct)
    {
        var changes = new List<Change>();
        try
        {
            await InvokeAsync(() => ReconcileAsync(tenant, manifest, true, changes, ct));
            return new(changes, InspectionComplete(changes));
        }
        catch (Exception ex) when (ex is not OperationCanceledException && !ct.IsCancellationRequested && changes.Count != 0)
        {
            throw new PartialApplyException(changes.ToArray(), ex);
        }
    }

    private static bool InspectionComplete(IEnumerable<Change> changes) =>
        !changes.Any(change => change.Step == "lockedSite" && change.Action == "skip");

    public Task<JsonElement> CaptureStateAsync(TenantContext tenant, string targetResourceUri, CancellationToken ct) =>
        InvokeAsync(() => CaptureAsync(tenant, SharePointContexts.TenantSite(tenant, targetResourceUri), ct));

    public async Task<bool> SiteAliasExistsAsync(TenantContext tenant, string alias, CancellationToken ct)
    {
        if (!Regex.IsMatch(alias, "\\A[A-Za-z0-9_-]{1,120}\\z", RegexOptions.CultureInvariant))
            throw new ArgumentException("Invalid SharePoint site alias.");
        using var context = await contexts.OpenAsync(tenant, new Uri(tenant.SpoRootUrl), ct);
        try
        {
            await InvokeAsync(() => context.Web.ExecuteRequestAsync(new ApiRequest(ApiRequestType.Graph,
                $"sites/{new Uri(tenant.SpoRootUrl).Host}:/sites/{Uri.EscapeDataString(alias)}?$select=id")));
            return true;
        }
        catch (WorkloadHttpException ex) when (ex.StatusCode == HttpStatusCode.NotFound) { return false; }
    }

    public async Task<OwnerHealthResult> CheckOwnerHealthAsync(TenantContext tenant, string[] owners,
        CancellationToken ct)
    {
        using var context = await contexts.OpenAsync(tenant, new Uri(tenant.SpoRootUrl), ct);
        var inactive = new List<string>();
        foreach (var owner in owners.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            ct.ThrowIfCancellationRequested();
            var key = Uri.EscapeDataString(owner);
            try
            {
                var response = await InvokeAsync(() => context.Web.ExecuteRequestAsync(new ApiRequest(ApiRequestType.Graph,
                    $"users/{key}?$select=accountEnabled")));
                using var document = JsonDocument.Parse(response.Response);
                if (!document.RootElement.TryGetProperty("accountEnabled", out var enabled)
                    || enabled.ValueKind != JsonValueKind.True)
                    inactive.Add(owner);
            }
            catch (WorkloadHttpException ex) when (ex.StatusCode == HttpStatusCode.NotFound)
            {
                inactive.Add(owner);
            }
        }
        return new OwnerHealthResult(owners.Distinct(StringComparer.OrdinalIgnoreCase).Count() - inactive.Count,
            inactive.ToArray());
    }

    private async Task<List<Change>> ReconcileAsync(TenantContext tenant, WorkspaceManifest manifest, bool apply,
        List<Change> changes, CancellationToken ct)
    {
        if (manifest.TenantId != tenant.Id) throw new ArgumentException("Workspace belongs to another tenant.");
        using var document = JsonDocument.Parse(manifest.ManifestJson);
        var desired = SharePointManifest.Parse(document.RootElement);
        var errors = desired.Validate();
        if (errors.Count != 0) throw new ArgumentException(string.Join(" ", errors));
        var target = SharePointContexts.TenantSite(tenant, manifest.TargetResourceUri);
        if (!Same(target.AbsoluteUri.TrimEnd('/'), SharePointContexts.TenantSite(tenant, desired.SiteUrl).AbsoluteUri.TrimEnd('/')))
            throw new ArgumentException("Manifest siteUrl disagrees with the workspace target.");
        using var root = await contexts.OpenAsync(tenant, new Uri(tenant.SpoRootUrl), ct);
        using var admin = await contexts.OpenAsync(tenant, new Uri(tenant.SpoAdminUrl), ct);
        var manager = admin.GetSiteCollectionManager();
        var vanity = new VanityUrlOptions { PortalUri = root.Uri, AdminCenterUri = admin.Uri };
        var site = await ResolveSiteAsync(root, manager, vanity, target, desired, manifest.Id);
        target = site.Url;
        var ownerNames = new List<string>();
        foreach (var owner in desired.AccessControl?.Owners ?? [])
        {
            ct.ThrowIfCancellationRequested();
            ownerNames.Add(await ResolveOwnerAsync(root, owner.UpnOrEntraId));
        }
        string? initialManagedOwner = null;

        var wantedLock = desired.Lifecycle is { ArchiveOnExpiry: true, ReviewDueAt: { } due, LockState: not "NoAccess" } && due <= DateTimeOffset.UtcNow
            ? "ReadOnly" : desired.Lifecycle?.LockState;
        if (site.Properties is null)
        {
            if (ownerNames.Count == 0) throw new ArgumentException("An owner is required to create a SharePoint site.");
            if (!apply)
            {
                Record(changes, "site", "create", target.AbsoluteUri, after: new { desired.Title, desired.Template, desired.Lcid });
                foreach (var step in new (string Name, object? Desired)[]
                {
                    ("access", desired.AccessControl), ("hub", desired.Hub),
                    ("quotas", desired.Quotas), ("compliance", desired.Compliance),
                    ("theme", desired.Theme?.Mode == "inherit" ? null : desired.Theme), ("libraries", desired.Libraries),
                    ("packages", desired.Packages), ("extensions", desired.Extensions), ("navigation", desired.Navigation),
                    ("pages", desired.Pages), ("lifecycle", wantedLock)
                })
                    if (step.Desired is not null) Record(changes, step.Name, "update", target.AbsoluteUri, after: step.Desired);
                return changes;
            }

            CommonNoGroupSiteOptions options = desired.Template == "CommunicationSite"
                ? new CommunicationSiteOptions(target, desired.Title) : new TeamSiteWithoutGroupOptions(target, desired.Title);
            options.Owner = ownerNames[0];
            if (desired.Lcid is int lcid) options.Language = (Language)lcid;
            if (desired.Compliance?.SensitivityLabelId is { } sensitivityLabelId)
                options.SensitivityLabelId = sensitivityLabelId;
            using var provisioned = await manager.CreateSiteCollectionAsync(options, vanityUrlOptions: vanity);
            initialManagedOwner = ownerNames[0];
            Record(changes, "site", "create", target.AbsoluteUri, after: new { desired.Title, desired.Template, desired.Lcid });
            site = (target, await manager.GetSiteCollectionPropertiesAsync(target, vanity));
            await SaveManagedOwnersAsync(manifest, [OwnerLogin(initialManagedOwner)], ct);
        }

        var properties = site.Properties;
        var originalLock = properties.LockState ?? "Unlock";
        var currentlyInaccessible = Same(originalLock, "NoAccess");
        if (currentlyInaccessible && (!apply || wantedLock is null or "NoAccess"))
        {
            if (wantedLock is not null && !Same(wantedLock, originalLock))
                Record(changes, "lifecycle", "unlock", target.AbsoluteUri, originalLock, wantedLock);
            Record(changes, "lockedSite", "skip", target.AbsoluteUri,
                after: new { reason = "Content could not be inspected while the site has NoAccess lock state." });
            return changes;
        }
        if (apply && ((wantedLock == "Unlock" && !Same(originalLock, "Unlock")) ||
            (wantedLock == "ReadOnly" && currentlyInaccessible)))
        {
            properties.LockState = wantedLock;
            await properties.UpdateAsync(vanity);
            Record(changes, "lifecycle", "unlock", target.AbsoluteUri, originalLock, wantedLock);
        }
        var contentIsReadOnly = Same(properties.LockState, "ReadOnly");
        var mutateContent = apply && !contentIsReadOnly;
        var contentChanges = apply && contentIsReadOnly ? new List<Change>() : changes;
        await ReconcileQuotaAndLabelAsync(properties, target, desired.Quotas, desired.Compliance,
            mutateContent, contentChanges, vanity);
        using var context = await contexts.OpenAsync(tenant, target, ct);
        if (desired.Lcid is int desiredLanguage)
        {
            await context.Web.LoadAsync(w => w.Language);
            if (context.Web.Language != desiredLanguage)
                throw new ArgumentException("The existing site's language cannot be reconciled in place.");
        }
        if (!string.Equals(properties.Title, desired.Title, StringComparison.Ordinal))
        {
            var originalTitle = properties.Title;
            if (mutateContent)
            {
                properties.Title = desired.Title;
                await properties.UpdateAsync(vanity);
            }
            Record(contentChanges, "title", "update", target.AbsoluteUri, originalTitle, desired.Title);
        }
        await ReconcileAccessAsync(tenant, manifest, initialManagedOwner, context, properties, vanity,
            desired.AccessControl, ownerNames, mutateContent, contentChanges, ct);
        if (desired.Hub is not null)
        {
            var hub = desired.Hub.Action == "Join" ? desired.Hub.HubSiteId : Guid.Empty;
            if (properties.HubSiteId != hub)
            {
                if (properties.IsHubSite) throw new ArgumentException("A hub site cannot be managed as a hub member.");
                if (mutateContent)
                {
                    var success = hub == Guid.Empty ? await context.Site.UnJoinHubSiteAsync() :
                        await context.Site.JoinHubSiteAsync(hub);
                    if (!success) throw new InvalidOperationException("SharePoint did not confirm the hub change.");
                }
                Record(contentChanges, "hub", "update", target.AbsoluteUri, properties.HubSiteId, hub);
            }
        }
        await ReconcileThemeAsync(context, admin, desired.Theme, mutateContent, contentChanges, ct);
        await ReconcileLibrariesAsync(context, desired.Libraries ?? [], mutateContent, contentChanges, ct);
        await ReconcilePackagesAsync(context, desired.Packages ?? [], mutateContent, contentChanges, ct);
        await ReconcileExtensionsAsync(context, desired.Extensions ?? [], mutateContent, contentChanges, ct);
        await ReconcileNavigationAsync(context, desired.Navigation?.TopNav ?? [], mutateContent, contentChanges, ct);
        await ReconcilePagesAsync(context, desired.Pages ?? [], mutateContent, contentChanges, ct);
        if (apply && contentIsReadOnly && contentChanges.Count != 0)
            throw new ArgumentException("Content changes require an unlocked SharePoint site. Set lifecycle.lockState to Unlock before applying these changes.");
        if (wantedLock is not null && !Same(wantedLock, properties.LockState ?? "Unlock"))
        {
            if (apply)
            {
                properties.LockState = wantedLock;
                await properties.UpdateAsync(vanity);
            }
            Record(changes, "lifecycle", wantedLock == "Unlock" ? "unlock" : "lock",
                target.AbsoluteUri, originalLock, wantedLock);
        }
        return changes;
    }

    private async Task SaveManagedOwnersAsync(WorkspaceManifest manifest, IEnumerable<string> owners, CancellationToken ct)
    {
        manifest.ManagedOwnersJson = JsonSerializer.Serialize(owners.Distinct(StringComparer.OrdinalIgnoreCase));
        await db.Database.ExecuteSqlInterpolatedAsync($"""
            UPDATE workspace_manifests
            SET managed_owners_json = CAST({manifest.ManagedOwnersJson} AS jsonb), updated_at = now()
            WHERE id = {manifest.Id} AND tenant_id = {manifest.TenantId}
            """, ct);
    }

    private static string OwnerLogin(string owner) => $"i:0#.f|membership|{owner}";

    private static async Task ReconcileQuotaAndLabelAsync(ISiteCollectionProperties properties, Uri target,
        Quotas? quotas, Compliance? compliance, bool apply, List<Change> changes, VanityUrlOptions vanity)
    {
        var updated = false;
        if (quotas?.StorageMaxMb is { } maximumMb)
        {
            var maximum = checked((long)maximumMb * 1024 * 1024);
            var current = properties.StorageMaximumLevel;
            if (current != maximum)
            {
                if (apply) { properties.StorageMaximumLevel = maximum; updated = true; }
                Record(changes, "storageQuota", "update", target.AbsoluteUri, current, maximum);
            }
        }
        if (quotas?.StorageWarningMb is { } warningMb)
        {
            var warning = checked((long)warningMb * 1024 * 1024);
            var current = properties.StorageWarningLevel;
            if (current != warning)
            {
                if (apply) { properties.StorageWarningLevel = warning; updated = true; }
                Record(changes, "storageWarning", "update", target.AbsoluteUri, current, warning);
            }
        }
        if (compliance?.SensitivityLabelId is { } labelId)
        {
            var current = properties.SensitivityLabel;
            if (current != labelId)
            {
                if (apply) { properties.SensitivityLabel = labelId; updated = true; }
                Record(changes, "sensitivityLabel", "update", target.AbsoluteUri, current, labelId);
            }
        }
        if (updated) await properties.UpdateAsync(vanity);
    }

    private static async Task<(Uri Url, ISiteCollectionProperties? Properties)> ResolveSiteAsync(
        PnPContext root, ISiteCollectionManager manager, VanityUrlOptions vanity, Uri requested,
        SharePointManifest desired, Guid manifestId)
    {
        var path = requested.AbsolutePath.TrimEnd('/');
        var fallbackAlias = $"{desired.NamingPolicy?.Prefix}{desired.SiteAlias}-{manifestId.ToString("N")[..8]}";
        var expectedTemplate = desired.Template == "CommunicationSite" ? "SITEPAGEPUBLISHING#0" : "STS#3";
        var properties = await ReadPropertiesAsync(root, manager, vanity, requested);
        var compatible = properties is null || Same(properties.Template, expectedTemplate);
        if (desired.NamingPolicy?.AutoResolveCollision != true)
            return compatible ? (requested, properties) :
                throw new ArgumentException("The requested URL is occupied by a different site template.");
        var fallback = SiteWithAlias(requested, path, fallbackAlias);
        var fallbackProperties = await ReadPropertiesAsync(root, manager, vanity, fallback);
        if (fallbackProperties is not null)
            return Same(fallbackProperties.Template, expectedTemplate) ? (fallback, fallbackProperties) :
                throw new ArgumentException("The collision fallback URL is occupied by a different site template.");
        return compatible ? (requested, properties) : (fallback, null);
    }

    private static Uri SiteWithAlias(Uri site, string path, string alias)
    {
        if (!SharePointManifest.Segment(alias)) throw new ArgumentException("Resolved site alias exceeds supported length.");
        return new UriBuilder(site) { Path = path[..(path.LastIndexOf('/') + 1)] + alias }.Uri;
    }

    private static async Task<ISiteCollectionProperties?> ReadPropertiesAsync(PnPContext root,
        ISiteCollectionManager manager, VanityUrlOptions vanity, Uri site)
    {
        var response = await RestAsync(root, HttpMethod.Get, $"_api/SPSiteManager/status?url='{Uri.EscapeDataString(site.AbsoluteUri)}'");
        using var document = JsonDocument.Parse(response.Response);
        return document.RootElement.GetProperty("SiteStatus").GetInt32() switch
        {
            0 => null,
            1 => throw new WorkloadHttpException("SharePoint site provisioning is still in progress.", HttpStatusCode.ServiceUnavailable),
            2 or 4 => await manager.GetSiteCollectionPropertiesAsync(site, vanity),
            _ => throw new InvalidOperationException("SharePoint reported a site provisioning failure.")
        };
    }

    private static async Task<string> ResolveOwnerAsync(PnPContext context, string identity)
    {
        if (!Guid.TryParse(identity, out var id)) return identity;
        var result = await context.Web.ExecuteRequestAsync(new ApiRequest(ApiRequestType.Graph, $"users/{id}?$select=userPrincipalName"));
        using var document = JsonDocument.Parse(result.Response);
        return document.RootElement.GetProperty("userPrincipalName").GetString()
            ?? throw new ArgumentException("Owner does not have a user principal name.");
    }

    private static async Task<T> InvokeAsync<T>(Func<Task<T>> action)
    {
        try { return await action(); }
        catch (PnPException ex) when (ex.Error is ServiceError)
        {
            var error = (ServiceError)ex.Error;
            var status = (HttpStatusCode)error.HttpResponseCode;
            var retryHeader = error.AdditionalData?.FirstOrDefault(item => Same(item.Key, "Retry-After")).Value?.ToString();
            var retryAfter = RetryConditionHeaderValue.TryParse(retryHeader, out var parsed)
                ? parsed.Delta ?? parsed.Date - DateTimeOffset.UtcNow : null;
            throw new WorkloadHttpException("Microsoft 365 rejected the SharePoint operation.", status, retryAfter, error.ClientRequestId);
        }
    }

    private static Task<ApiRequestResponse> RestAsync(PnPContext context, HttpMethod method, string path, object? body = null,
        Dictionary<string, string>? headers = null)
    {
        headers ??= new();
        headers["Accept"] = "application/json;odata=nometadata";
        return context.Web.ExecuteRequestAsync(new ApiRequest(method, ApiRequestType.SPORest, path,
            body is null ? null : JsonSerializer.Serialize(body), headers));
    }

    private static bool Same(string? first, string? second) =>
        string.Equals(first, second, StringComparison.OrdinalIgnoreCase);

    private static void Record(List<Change> changes, string step, string action, string target, object? before = null,
        object? after = null, string? requestId = null) =>
        changes.Add(new Change(step, action, target, JsonSerializer.SerializeToElement(new { before, after }, SharePointManifest.Json), requestId));

    private static string? RequestId(ApiRequestResponse? response) =>
        response?.Headers?.FirstOrDefault(header => Same(header.Key, "SPRequestGuid")).Value;
}

public sealed class PartialApplyException(IReadOnlyList<Change> changes, Exception cause)
    : Exception("SharePoint apply stopped after completing some changes.", cause)
{
    public IReadOnlyList<Change> Changes { get; } = changes;
}
