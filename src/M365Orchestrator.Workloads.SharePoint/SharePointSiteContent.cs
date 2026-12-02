using System.Globalization;
using System.Text.Json;
using PnP.Core;
using PnP.Core.Admin.Model.SharePoint;
using PnP.Core.Model.Security;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;
using M365Orchestrator.Domain;

namespace M365Orchestrator.Workloads.SharePoint;

public sealed partial class SharePointWorkloadProvider
{
    private async Task ReconcileAccessAsync(TenantContext tenant, WorkspaceManifest manifest, string? initialManagedOwner,
        PnPContext site, ISiteCollectionProperties properties,
        VanityUrlOptions vanity, AccessControl? access, List<string> owners, bool apply, List<Change> changes,
        CancellationToken ct)
    {
        if (access is null) return;
        if (access.SharingCapability is { } sharing &&
            Enum.Parse<SharingCapabilities>(sharing) != properties.SharingCapability)
        {
            var before = properties.SharingCapability;
            if (apply)
            {
                properties.SharingCapability = Enum.Parse<SharingCapabilities>(sharing);
                await properties.UpdateAsync(vanity);
            }
            Record(changes, "sharing", "update", site.Uri.AbsoluteUri, before.ToString(), sharing);
        }
        if (owners.Count != 0 || initialManagedOwner is not null)
        {
            await site.Web.LoadAsync(w => w.AssociatedOwnerGroup);
            var group = site.Web.AssociatedOwnerGroup;
            await group.Users.LoadAsync(u => u.Id, u => u.LoginName, u => u.UserPrincipalName);
            var existing = group.Users.AsRequested().ToDictionary(u => u.LoginName, StringComparer.OrdinalIgnoreCase);
            var managed = (JsonSerializer.Deserialize<string[]>(manifest.ManagedOwnersJson) ?? [])
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (initialManagedOwner is not null) managed.Add(OwnerLogin(initialManagedOwner));
            foreach (var owner in owners.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                ct.ThrowIfCancellationRequested();
                var login = OwnerLogin(owner);
                if (existing.ContainsKey(login)) continue;
                if (apply)
                {
                    await group.AddUserAsync(login);
                    managed.Add(login);
                    await SaveManagedOwnersAsync(manifest, managed, ct);
                }
                Record(changes, "owner", "update", site.Uri.AbsoluteUri, after: new { owner });
            }
            var wanted = owners.Select(OwnerLogin).ToHashSet(StringComparer.OrdinalIgnoreCase);
            var stale = managed.Where(login => !wanted.Contains(login)).ToArray();
            if (stale.Length != 0)
            {
                var required = access.EnforceMinimumOwners ? access.MinimumOwners : 1;
                var remainingOwners = owners.Concat(existing.Where(entry => !stale.Contains(entry.Key, StringComparer.OrdinalIgnoreCase))
                    .Select(entry => entry.Value.UserPrincipalName).OfType<string>());
                var health = await CheckOwnerHealthAsync(tenant, remainingOwners.Distinct(StringComparer.OrdinalIgnoreCase).ToArray(), ct);
                if (health.ActiveOwnerCount < required)
                    throw new InvalidOperationException("Owner removal was paused because the desired active owners are below the configured minimum.");
                foreach (var login in stale)
                {
                    ct.ThrowIfCancellationRequested();
                    if (existing.TryGetValue(login, out var user) && apply)
                        await group.RemoveUserAsync(user.Id);
                    managed.Remove(login);
                    if (apply) await SaveManagedOwnersAsync(manifest, managed, ct);
                    Record(changes, "owner", "delete", site.Uri.AbsoluteUri, before: new { login });
                }
            }
        }
        if (access.RoleAssignments is not { Length: > 0 } roles) return;
        await site.Web.RoleDefinitions.LoadAsync(x => x.Id, x => x.RoleTypeKind);
        await site.Web.RoleAssignments.LoadAsync(x => x.PrincipalId, x => x.RoleDefinitions);
        await site.Web.SiteUsers.LoadAsync(x => x.Id, x => x.LoginName);
        foreach (var role in roles)
        {
            ct.ThrowIfCancellationRequested();
            var kind = role.RoleDefinition == "Edit" ? RoleType.Editor : RoleType.Reader;
            var definition = site.Web.RoleDefinitions.AsRequested().Single(x => x.RoleTypeKind == kind);
            var login = await GroupClaimAsync(site, role.EntraGroupId);
            var user = site.Web.SiteUsers.AsRequested().FirstOrDefault(x => Same(x.LoginName, login));
            if (user is not null &&
                site.Web.RoleAssignments.AsRequested().Any(x => x.PrincipalId == user.Id &&
                    x.RoleDefinitions.AsRequested().Any(r => r.Id == definition.Id)))
                continue;

            ApiRequestResponse? response = null;
            if (apply)
            {
                user ??= await site.Web.EnsureUserAsync(login);
                response = await RestAsync(site, HttpMethod.Post,
                    $"_api/web/roleassignments/addroleassignment(principalid={user.Id},roledefid={definition.Id})");
            }
            Record(changes, "roleAssignment", "update", site.Uri.AbsoluteUri, after: role, requestId: RequestId(response));
        }
    }

    private static async Task<string> GroupClaimAsync(PnPContext site, Guid groupId)
    {
        var result = await site.Web.ExecuteRequestAsync(new ApiRequest(ApiRequestType.Graph,
            $"groups/{groupId:D}?$select=groupTypes,securityEnabled"));
        using var document = JsonDocument.Parse(result.Response);
        var group = document.RootElement;
        if (group.GetProperty("groupTypes").EnumerateArray().Any(value => value.GetString() == "Unified"))
            return $"c:0o.c|federateddirectoryclaimprovider|{groupId:D}";
        if (group.GetProperty("securityEnabled").GetBoolean())
            return $"c:0t.c|tenant|{groupId:D}";
        throw new ArgumentException("Role assignments require Microsoft 365 or security groups.");
    }

    private static async Task ReconcileLibrariesAsync(PnPContext site, Library[] libraries,
        bool apply, List<Change> changes, CancellationToken ct)
    {
        if (libraries.Length == 0) return;
        await site.Web.LoadAsync(w => w.ServerRelativeUrl);
        await site.Web.Lists.LoadAsync(l => l.Title, l => l.RootFolder, l => l.TemplateType, l => l.EnableVersioning);
        foreach (var list in site.Web.Lists.AsRequested())
            await list.RootFolder.EnsurePropertiesAsync(folder => folder.ServerRelativeUrl);
        foreach (var desired in libraries)
        {
            ct.ThrowIfCancellationRequested();
            var template = Enum.Parse<ListTemplateType>(desired.Template);
            var parent = site.Web.ServerRelativeUrl.TrimEnd('/') + (template == ListTemplateType.GenericList ? "/Lists" : "");
            var path = $"{parent}/{desired.UrlSegment}";
            var list = site.Web.Lists.AsRequested().FirstOrDefault(item => Same(item.RootFolder.ServerRelativeUrl, path));
            if (list is null)
            {
                if (site.Web.Lists.AsRequested().Any(x => Same(x.Title, desired.UrlSegment) || Same(x.Title, desired.Title)))
                    throw new ArgumentException("A list with the requested title already exists at a different URL.");
                if (apply) list = await site.Web.Lists.AddAsync(desired.UrlSegment, template);
                Record(changes, "library", "create", path, after: new { desired.Title, desired.Template, desired.EnableVersioning });
            }
            if (list is not null)
            {
                await list.LoadAsync(l => l.Title, l => l.RootFolder, l => l.TemplateType, l => l.EnableVersioning);
                await list.RootFolder.EnsurePropertiesAsync(folder => folder.ServerRelativeUrl);
                if (list.TemplateType != template || !Same(list.RootFolder.ServerRelativeUrl, path))
                    throw new ArgumentException("The SharePoint list URL or template does not match the manifest.");
                if (list.Title != desired.Title || desired.EnableVersioning is bool versioning && versioning != list.EnableVersioning)
                {
                    var before = new { list.Title, list.EnableVersioning };
                    if (apply)
                    {
                        list.Title = desired.Title;
                        if (desired.EnableVersioning is bool value) list.EnableVersioning = value;
                        await list.UpdateAsync();
                    }
                    Record(changes, "library", "update", path, before, new { desired.Title, desired.EnableVersioning });
                }
            }
            if (desired.Folders is not { Length: > 0 }) continue;
            if (list is not null) await list.RootFolder.Folders.LoadAsync(f => f.Name);
            var folders = list?.RootFolder.Folders.AsRequested().Select(f => f.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
            foreach (var folder in desired.Folders)
            {
                if (folders?.Contains(folder) == true) continue;
                ct.ThrowIfCancellationRequested();
                if (apply && list is not null) await list.RootFolder.AddFolderAsync(folder);
                Record(changes, "folder", "create", $"{path}/{folder}");
            }
        }
    }

    private static async Task ReconcileExtensionsAsync(PnPContext site, Extension[] extensions,
        bool apply, List<Change> changes, CancellationToken ct)
    {
        foreach (var group in extensions.GroupBy(x => x.Scope))
        {
            var collection = group.Key == "Site" ? site.Site.UserCustomActions : site.Web.UserCustomActions;
            await collection.LoadAsync(a => a.ClientSideComponentId, a => a.Location, a => a.ClientSideComponentProperties,
                a => a.Name, a => a.Title);
            foreach (var desired in group)
            {
                ct.ThrowIfCancellationRequested();
                var existing = collection.AsRequested().Where(a => a.ClientSideComponentId == desired.ClientSideComponentId &&
                    Same(a.Location, desired.Location)).ToArray();
                if (existing.Length > 1) throw new ArgumentException("Multiple custom actions match the same extension.");
                var action = existing.SingleOrDefault();
                if (action is not null && JsonMatches(action.ClientSideComponentProperties, desired.Properties) &&
                    action.Name == desired.Name && action.Title == desired.Name)
                    continue;
                var json = desired.Properties.GetRawText();
                if (apply && action is null)
                    await collection.AddAsync(new AddUserCustomActionOptions
                    {
                        Name = desired.Name, Title = desired.Name, ClientSideComponentId = desired.ClientSideComponentId,
                        Location = desired.Location, ClientSideComponentProperties = json
                    });
                else if (apply && action is not null)
                {
                    action.Name = desired.Name;
                    action.Title = desired.Name;
                    action.ClientSideComponentProperties = json;
                    await action.UpdateAsync();
                }
                Record(changes, "extension", action is null ? "create" : "update", site.Uri.AbsoluteUri, after: desired);
            }
        }
    }

    private static async Task ReconcileNavigationAsync(PnPContext site, NavLink[] links,
        bool apply, List<Change> changes, CancellationToken ct)
    {
        if (links.Length == 0) return;
        var collection = site.Web.Navigation.TopNavigationBar;
        var nodes = await collection.ToListAsync();
        var siteBase = new Uri(site.Uri.AbsoluteUri.TrimEnd('/') + "/");
        foreach (var link in links)
        {
            ct.ThrowIfCancellationRequested();
            var uri = new Uri(siteBase, link.Url);
            var matching = nodes.Where(n => Uri.TryCreate(siteBase, n.Url, out var existing) &&
                Same(existing.AbsoluteUri, uri.AbsoluteUri)).ToArray();
            if (matching.Length > 1) throw new ArgumentException("Multiple navigation nodes match the desired URL.");
            var node = matching.SingleOrDefault();
            if (node is not null && node.IsExternal != link.IsExternal)
                throw new ArgumentException("Existing navigation link has a different external-link setting.");
            if (node is not null && node.Title == link.Title) continue;
            ApiRequestResponse? response = null;
            if (apply && node is null)
                response = await RestAsync(site, HttpMethod.Post, "_api/web/navigation/TopNavigationBar",
                    new { link.Title, Url = link.IsExternal ? uri.AbsoluteUri : uri.PathAndQuery + uri.Fragment, link.IsExternal });
            else if (apply && node is not null)
            {
                node.Title = link.Title;
                await node.UpdateAsync();
            }
            Record(changes, "navigation", node is null ? "create" : "update", uri.AbsoluteUri, after: link,
                requestId: RequestId(response));
        }
    }

    private static async Task ReconcilePackagesAsync(PnPContext site, SitePackage[] packages,
        bool apply, List<Change> changes, CancellationToken ct)
    {
        if (!packages.Any(p => p.InstallOnSite)) return;
        var manager = site.GetTenantAppManager();
        var available = await manager.GetAvailableAsync();
        foreach (var package in packages.Where(p => p.InstallOnSite))
        {
            ct.ThrowIfCancellationRequested();
            var minimum = NormalizeVersion(Version.Parse(package.MinVersion));
            var current = available.Where(p => p.ProductId == package.SolutionId && p.Deployed)
                .OrderByDescending(p => p.AppCatalogVersion).FirstOrDefault();
            if (current?.AppCatalogVersion is not { } catalogVersion || NormalizeVersion(catalogVersion) < minimum)
                throw new ArgumentException($"Solution {package.SolutionId:D} is not deployed at the required version.");
            if (current.SkipDeploymentFeature ||
                (current.InstalledVersion is { } installedVersion && NormalizeVersion(installedVersion) >= minimum)) continue;
            var installed = current.InstalledVersion is not null && NormalizeVersion(current.InstalledVersion) > new Version(0, 0, 0, 0);
            if (apply && !(installed ? await manager.UpgradeAsync(current.Id) : await manager.InstallAsync(current.Id)))
                throw new InvalidOperationException("SharePoint did not confirm site package installation.");
            Record(changes, "sitePackage", installed ? "update" : "create", site.Uri.AbsoluteUri,
                current.InstalledVersion?.ToString(), current.AppCatalogVersion.ToString());
        }
    }

    private static async Task ReconcileThemeAsync(PnPContext site, PnPContext admin, Theme? theme, bool apply,
        List<Change> changes, CancellationToken ct)
    {
        if (theme is null || theme.Mode == "inherit") return;
        ct.ThrowIfCancellationRequested();
        var branding = site.Web.GetBrandingManager();
        var available = await branding.GetAvailableThemesAsync();
        var selected = available.FirstOrDefault(x => Same(x.Name, theme.Name) && x.IsCustomTheme == (theme.Mode != "siteBuiltIn"));
        if (theme.Mode != "tenantCustomUpsert" && selected is null)
            throw new ArgumentException("The requested SharePoint theme is unavailable.");

        var wanted = theme.Palette ?? Palette(selected?.ThemeJson);
        if (wanted.Count == 0) throw new ArgumentException("The requested theme has no readable palette.");
        var catalogChanged = theme.Mode == "tenantCustomUpsert" &&
            (selected is null || !PaletteMatches(Palette(selected.ThemeJson), wanted) ||
             IsInverted(selected.ThemeJson) != theme.IsInverted);
        if (catalogChanged)
        {
            ApiRequestResponse? response = null;
            if (apply)
            {
                var path = "_api/thememanager/" + (selected is null ? "AddTenantTheme" : "UpdateTenantTheme");
                var themeJson = JsonSerializer.Serialize(new { palette = wanted, isInverted = theme.IsInverted });
                response = await RestAsync(admin, HttpMethod.Post, path, new { name = theme.Name, themeJson });
            }
            Record(changes, "tenantTheme", selected is null ? "create" : "update", admin.Uri.AbsoluteUri,
                after: theme, requestId: RequestId(response));
        }

        await site.Web.LoadAsync(w => w.ThemeData, w => w.PrimaryColor);
        var current = Palette(site.Web.ThemeData);
        var wantedInverted = theme.Mode == "tenantCustomUpsert" ? theme.IsInverted : IsInverted(selected?.ThemeJson);
        if (PaletteMatches(current, wanted) && IsInverted(site.Web.ThemeData) == wantedInverted) return;
        if (!catalogChanged && current.Count == 0 && selected is not null &&
            ReferenceEquals(UniquePrimaryTheme(available, site.Web.PrimaryColor), selected)) return;
        ApiRequestResponse? applied = null;
        if (apply)
        {
            if (theme.Mode == "siteBuiltIn") await branding.SetThemeAsync(selected!);
            else applied = await RestAsync(site, HttpMethod.Post, "_api/thememanager/ApplyTheme", new { name = theme.Name });
        }
        Record(changes, "theme", "update", site.Uri.AbsoluteUri, after: theme, requestId: RequestId(applied));
    }

    private static Version NormalizeVersion(Version version) =>
        new(version.Major, version.Minor, Math.Max(version.Build, 0), Math.Max(version.Revision, 0));

    private static ITheme? UniquePrimaryTheme(IEnumerable<ITheme> available, string? siteColor)
    {
        if (string.IsNullOrWhiteSpace(siteColor)) return null;
        var matches = available.Where(theme => Palette(theme.ThemeJson).TryGetValue("themePrimary", out var primary) &&
            Same(primary, siteColor)).Take(2).ToArray();
        return matches.Length == 1 ? matches[0] : null;
    }

    private static bool PaletteMatches(Dictionary<string, string> actual, Dictionary<string, string> wanted) =>
        wanted.Count != 0 && wanted.All(item => actual.TryGetValue(item.Key, out var color) && Same(item.Value, color));

    private static Dictionary<string, string> Palette(string? json)
    {
        var colors = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        if (string.IsNullOrWhiteSpace(json)) return colors;
        try
        {
            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return colors;
            var palette = root.TryGetProperty("palette", out var child) ? child : root;
            if (palette.ValueKind != JsonValueKind.Object) return colors;
            foreach (var color in palette.EnumerateObject())
            {
                if (color.Value.ValueKind == JsonValueKind.String && color.Value.GetString() is { } value && value.StartsWith('#'))
                    colors[color.Name] = value;
                else if (color.Value.ValueKind == JsonValueKind.Object && color.Value.TryGetProperty("R", out var red) &&
                    color.Value.TryGetProperty("G", out var green) && color.Value.TryGetProperty("B", out var blue))
                    colors[color.Name] = string.Create(CultureInfo.InvariantCulture, $"#{red.GetByte():x2}{green.GetByte():x2}{blue.GetByte():x2}");
            }
        }
        catch (JsonException) { colors.Clear(); }
        catch (FormatException) { colors.Clear(); }
        return colors;
    }

    private static bool IsInverted(string? json)
    {
        if (string.IsNullOrWhiteSpace(json)) return false;
        try
        {
            using var document = JsonDocument.Parse(json);
            return document.RootElement.ValueKind == JsonValueKind.Object &&
                document.RootElement.TryGetProperty("isInverted", out var value) && value.ValueKind == JsonValueKind.True;
        }
        catch (JsonException) { return false; }
    }

    private static bool JsonMatches(string? actual, JsonElement desired)
    {
        if (string.IsNullOrEmpty(actual)) actual = "{}";
        try
        {
            using var existing = JsonDocument.Parse(actual);
            return JsonElement.DeepEquals(existing.RootElement, desired);
        }
        catch (JsonException) { return false; }
    }
}
