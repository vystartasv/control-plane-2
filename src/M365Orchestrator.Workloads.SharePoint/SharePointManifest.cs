using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using PnP.Core.Admin.Model.SharePoint;

namespace M365Orchestrator.Workloads.SharePoint;

internal sealed record SharePointManifest(
    string SchemaVersion, string WorkloadType, string SiteUrl, string SiteAlias, string Title,
    string Template, int? Lcid, NamingPolicy? NamingPolicy, Lifecycle? Lifecycle, Hub? Hub,
    AccessControl? AccessControl, Theme? Theme, Library[]? Libraries, Navigation? Navigation,
    Extension[]? Extensions, Page[]? Pages, SitePackage[]? Packages, Notifications? Notifications,
    Quotas? Quotas = null, Compliance? Compliance = null)
{
    internal static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web)
    {
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        RespectNullableAnnotations = true,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow
    };

    internal static SharePointManifest Parse(JsonElement spec)
    {
        if (spec.ValueKind != JsonValueKind.Object) throw new JsonException("A manifest object is required.");
        RejectDuplicateProperties(spec);
        return spec.Deserialize<SharePointManifest>(Json) ?? throw new JsonException("A manifest object is required.");
    }

    private static void RejectDuplicateProperties(JsonElement value)
    {
        if (value.ValueKind == JsonValueKind.Object)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var property in value.EnumerateObject())
            {
                if (!names.Add(property.Name)) throw new JsonException("Duplicate property in manifest.");
                RejectDuplicateProperties(property.Value);
            }
        }
        else if (value.ValueKind == JsonValueKind.Array)
            foreach (var item in value.EnumerateArray()) RejectDuplicateProperties(item);
    }

    internal List<string> Validate()
    {
        var errors = new List<string>();
        void Check(bool condition, string message) { if (!condition) errors.Add(message); }

        Check((SchemaVersion is "1.0" or "1.1") && WorkloadType == "sharepoint", "Expected SharePoint schema version 1.0 or 1.1.");
        Check(!string.IsNullOrWhiteSpace(Title) && Title.Length <= 255, "A site title of up to 255 characters is required.");
        Check(Segment(SiteAlias), "siteAlias must be a URL-safe path segment.");
        Check(Template is "CommunicationSite" or "TeamSite", "template must be CommunicationSite or TeamSite.");
        Check(Lcid is null or > 0 and <= ushort.MaxValue, "lcid must be a positive LCID.");
        try
        {
            var site = SharePointContexts.Parse(SiteUrl);
            var path = site.AbsolutePath.TrimEnd('/');
            Check((path.StartsWith("/sites/", StringComparison.OrdinalIgnoreCase) ||
                path.StartsWith("/teams/", StringComparison.OrdinalIgnoreCase)) &&
                path.Count(c => c == '/') == 2 && Same(path[(path.LastIndexOf('/') + 1)..], SiteAlias),
                "siteUrl must be a /sites/ or /teams/ site collection whose last segment matches siteAlias.");
        }
        catch (ArgumentException ex) { errors.Add(ex.Message); }

        if (NamingPolicy?.Prefix is { Length: > 0 } prefix)
            Check(Segment(prefix), "namingPolicy.prefix must be URL-safe.");
        if (NamingPolicy?.AutoResolveCollision == true)
            Check((SiteAlias?.Length ?? 0) + (NamingPolicy.Prefix?.Length ?? 0) + 9 <= 120,
                "The collision fallback alias must fit within 120 characters.");

        if (Lifecycle is not null)
        {
            Check(Lifecycle.LockState is "Unlock" or "ReadOnly" or "NoAccess", "Invalid lifecycle.lockState.");
            Check(!Lifecycle.ArchiveOnExpiry || Lifecycle.ReviewDueAt.HasValue, "archiveOnExpiry requires reviewDueAt.");
            Check(Lifecycle.AutoLockOnOverdueDays is >= 0 and <= 3650,
                "lifecycle.autoLockOnOverdueDays must be between 0 and 3650.");
        }
        if (Quotas is not null)
        {
            Check(Quotas.StorageMaxMb is null or > 0, "quotas.storageMaxMb must be positive when specified.");
            Check(Quotas.StorageWarningMb is null or > 0, "quotas.storageWarningMb must be positive when specified.");
            Check(Quotas.StorageMaxMb is null || Quotas.StorageWarningMb is null
                || Quotas.StorageWarningMb <= Quotas.StorageMaxMb,
                "quotas.storageWarningMb cannot exceed storageMaxMb.");
            Check((Quotas.StorageMaxMb is null or <= 2_097_152)
                && (Quotas.StorageWarningMb is null or <= 2_097_152),
                "Storage quotas cannot exceed 2,097,152 MB.");
        }
        if (Compliance?.SensitivityLabelId is { } labelId)
            Check(labelId != Guid.Empty, "compliance.sensitivityLabelId cannot be empty.");
        if (Hub is not null)
            Check(Hub.Action == "Unjoin" || (Hub.Action == "Join" && Hub.HubSiteId != Guid.Empty),
                "hub must be Unjoin or Join with a non-empty hubSiteId.");

        if (AccessControl is not null)
        {
            Check(AccessControl.SharingCapability is null || Named<SharingCapabilities>(AccessControl.SharingCapability),
                "Invalid accessControl.sharingCapability.");
            Check((AccessControl.Owners ?? []).All(x => x is not null && x.PrincipalType == "User" && Identity(x.UpnOrEntraId)),
                "Owners must be users identified by UPN or Entra object ID.");
            Check(Unique(AccessControl.RoleAssignments, x => x.EntraGroupId.ToString()) && (AccessControl.RoleAssignments ?? []).All(x => x is not null && x.EntraGroupId != Guid.Empty &&
                x.RoleDefinition is "Read" or "Edit"), "Role assignments require an Entra group ID and the Read or Edit role.");
            Check(!AccessControl.EnforceMinimumOwners || AccessControl.MinimumOwners is >= 1 and <= 20,
                "accessControl.minimumOwners must be between 1 and 20 when owner enforcement is enabled.");
            Check(!AccessControl.EnforceMinimumOwners || (AccessControl.Owners ?? []).Select(owner => owner.UpnOrEntraId)
                .Distinct(StringComparer.OrdinalIgnoreCase).Count() >= AccessControl.MinimumOwners,
                "accessControl.owners must include at least minimumOwners distinct users when enforcement is enabled.");
        }
        if (Theme is not null)
        {
            Check(Theme.Mode is "inherit" or "tenantExisting" or "siteBuiltIn" or "tenantCustomUpsert", "Invalid theme mode.");
            Check(Theme.Mode == "inherit" || !string.IsNullOrWhiteSpace(Theme.Name), "Theme name is required.");
            Check(Theme.Mode == "tenantCustomUpsert" || Theme.Palette is null,
                "A palette is only supported with tenantCustomUpsert.");
            Check(Theme.Mode != "tenantCustomUpsert" || Theme.Palette is { Count: > 0 } &&
                Theme.Palette.All(entry => Segment(entry.Key) && Regex.IsMatch(entry.Value ?? "", "^#[0-9a-fA-F]{6}$")),
                "Custom theme palette values must be six-digit hexadecimal colors.");
        }
        Check(Unique(Libraries, x => x.UrlSegment) && (Libraries ?? []).All(x => x is not null &&
            !string.IsNullOrWhiteSpace(x.Title) && Segment(x.UrlSegment) &&
            x.Template is "DocumentLibrary" or "GenericList" && Unique(x.Folders, v => v) &&
            (x.Folders ?? []).All(FolderName)), "Libraries require unique URL segments, a supported template and valid folder names.");
        Check(Unique(Navigation?.TopNav, x => x.Url) && (Navigation?.TopNav ?? []).All(x => x is not null &&
            !string.IsNullOrWhiteSpace(x.Title) && ValidNavigation(x)), "Navigation requires unique safe links and titles.");
        Check(Unique(Extensions, x => $"{x.Scope}:{x.Location}:{x.ClientSideComponentId}") && (Extensions ?? []).All(x => x is not null &&
            x.ClientSideComponentId != Guid.Empty && !string.IsNullOrWhiteSpace(x.Name) && x.Scope is "Site" or "Web" &&
            ExtensionLocation(x.Location) &&
            x.Properties.ValueKind == JsonValueKind.Object), "Extensions require unique component, scope and location, plus a properties object.");
        Check(Unique(Pages, x => x.PageName) && (Pages ?? []).All(x => x is not null &&
            PageFileName(x.PageName) && PageLayout(x.LayoutType) && Unique(x.Sections, s => s.SectionKey) &&
            (x.Sections ?? []).All(s => s is not null && Segment(s.SectionKey) && SectionTemplate(s.ZoneTemplate) &&
                s.WebParts is { Length: > 0 } && s.WebParts.All(w => w is not null && Segment(w.InstanceKey) && w.WebPartId != Guid.Empty &&
                    w.Properties.ValueKind == JsonValueKind.Object &&
                    (w.Column is null || w.Column > 0 && w.Column <= SectionColumns(s.ZoneTemplate)))) &&
            Unique((x.Sections ?? []).SelectMany(s => s.WebParts ?? []).ToArray(), w => w.InstanceKey)),
            "Pages require unique names, section keys and web-part instance keys, supported layouts and properties objects.");
        Check((Pages ?? []).Where(x => x is not null).All(x => x.LayoutType != "SingleWebPartAppPage" ||
            (x.Sections?.Sum(section => section?.WebParts?.Length ?? 0) ?? 0) == 1), "A single-web-part page requires exactly one web part.");
        Check((Pages ?? []).Count(x => x?.PromoteAsHomePage == true) <= 1, "Only one page can be promoted as home page.");
        Check(Unique(Packages, p => p.SolutionId.ToString()) && (Packages ?? []).All(x => x is not null &&
            x.SolutionId != Guid.Empty && Version.TryParse(x.MinVersion, out _)), "Packages require unique solution IDs and valid minimum versions.");
        if (Notifications?.WebhookUrl is { } webhook)
            Check(Uri.TryCreate(webhook, UriKind.Absolute, out var parsed) && parsed.Scheme == Uri.UriSchemeHttps &&
                parsed.UserInfo.Length == 0 && parsed.Fragment.Length == 0, "A notification webhook must be an HTTPS URL.");
        return errors;
    }

    internal static bool ExtensionLocation(string? value) => value is
        "ClientSideExtension.ApplicationCustomizer" or "ClientSideExtension.ListViewCommandSet.CommandBar" or
        "ClientSideExtension.ListViewCommandSet.ContextMenu" or "ClientSideExtension.ListViewCommandSet";

    internal static bool PageFileName(string? value) => value is not null &&
        Regex.IsMatch(value, @"^[A-Za-z0-9_-]+\.aspx$", RegexOptions.IgnoreCase);

    internal static bool PageLayout(string? value) => value is "Article" or "Home" or "SingleWebPartAppPage";
    internal static bool SectionTemplate(string? value) => SectionColumns(value) != 0;

    private static int SectionColumns(string? value) => value switch
    {
        "OneColumn" or "OneColumnFullWidth" => 1,
        "TwoColumn" or "TwoColumnLeft" or "TwoColumnRight" => 2,
        "ThreeColumn" => 3,
        _ => 0
    };

    internal static bool Segment(string? value) => value is { Length: > 0 and <= 120 } &&
        Regex.IsMatch(value, "^[A-Za-z0-9_-]+$");

    internal static bool FolderName(string? value) => value is { Length: > 0 and <= 255 } && value == value.Trim() &&
        !value.EndsWith('.') && !value.Equals("Forms", StringComparison.OrdinalIgnoreCase) &&
        !value.Any(c => char.IsControl(c) || "\"*/:<>?\\|#%".Contains(c));

    private static bool Same(string? first, string? second) =>
        string.Equals(first, second, StringComparison.OrdinalIgnoreCase);

    private static bool Identity(string? value) => value is { Length: > 0 and <= 254 } &&
        (Guid.TryParse(value, out var id) ? id != Guid.Empty : Regex.IsMatch(value, @"^[^\s@/\\|]+@[^\s@/\\|]+$"));

    private static bool Named<T>(string? value) where T : struct, Enum => value is not null &&
        Enum.GetNames<T>().Contains(value, StringComparer.Ordinal);

    private static bool ValidNavigation(NavLink item)
    {
        if (string.IsNullOrWhiteSpace(item.Url) || item.Url.Any(c => c == '\\' || char.IsControl(c))) return false;
        if (item.IsExternal)
            return Uri.TryCreate(item.Url, UriKind.Absolute, out var uri) &&
                uri.Scheme == Uri.UriSchemeHttps && uri.UserInfo.Length == 0;
        var site = new Uri("https://example.sharepoint.com/sites/workspace/");
        return !item.Url.Contains(':') && !item.Url.StartsWith("//", StringComparison.Ordinal) &&
            Uri.TryCreate(site, item.Url, out var resolved) && resolved.Host == site.Host &&
            !Uri.UnescapeDataString(resolved.AbsolutePath).StartsWith("//", StringComparison.Ordinal);
    }

    private static bool Unique<T>(T[]? values, Func<T, string> key) => values is null ||
        (values.All(value => value is not null) && values.Select(key).Distinct(StringComparer.OrdinalIgnoreCase).Count() == values.Length);
}

internal sealed record NamingPolicy(string? Prefix, bool AutoResolveCollision);
internal sealed record Lifecycle(string LockState, DateTimeOffset? ReviewDueAt, bool ArchiveOnExpiry,
    int AutoLockOnOverdueDays = 0);
internal sealed record Hub(Guid HubSiteId, string Action);
internal sealed record AccessControl(string? SharingCapability, Owner[]? Owners, GroupRole[]? RoleAssignments,
    bool EnforceMinimumOwners = false, int MinimumOwners = 2);
internal sealed record Owner(string UpnOrEntraId, string PrincipalType);
internal sealed record GroupRole(Guid EntraGroupId, string RoleDefinition);
internal sealed record Theme(string Mode, string? Name, Dictionary<string, string>? Palette, bool IsInverted = false);
internal sealed record Library(string Title, string UrlSegment, string Template, bool? EnableVersioning, string[]? Folders);
internal sealed record Navigation(NavLink[]? TopNav);
internal sealed record NavLink(string Title, string Url, bool IsExternal);
internal sealed record Extension(string Name, Guid ClientSideComponentId, string Location, string Scope, JsonElement Properties);
internal sealed record Page(string PageName, string LayoutType, bool PromoteAsHomePage, Section[]? Sections);
internal sealed record Section(string SectionKey, string ZoneTemplate, WebPart[]? WebParts);
internal sealed record WebPart(string InstanceKey, Guid WebPartId, string? Title, JsonElement Properties, int? Column = null);
internal sealed record SitePackage(Guid SolutionId, string MinVersion, bool InstallOnSite);
internal sealed record Notifications(string? WebhookUrl, bool NotifyOnDrift, bool NotifyOnComplete);
internal sealed record Quotas(int? StorageMaxMb, int? StorageWarningMb);
internal sealed record Compliance(Guid? SensitivityLabelId);
