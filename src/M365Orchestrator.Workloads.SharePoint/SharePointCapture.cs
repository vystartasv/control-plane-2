using System.Text.Json;
using PnP.Core.Admin.Model.SharePoint;
using PnP.Core.Model.SharePoint;
using PnP.Core.QueryModel;
using PnP.Core.Services;
using M365Orchestrator.Domain;

namespace M365Orchestrator.Workloads.SharePoint;

public sealed partial class SharePointWorkloadProvider
{
    private async Task<JsonElement> CaptureAsync(TenantContext tenant, Uri source, CancellationToken ct)
    {
        using var site = await contexts.OpenAsync(tenant, source, ct);
        await site.Web.LoadAsync(w => w.Title, w => w.Language, w => w.WebTemplate, w => w.WebTemplateConfiguration,
            w => w.ThemeData, w => w.PrimaryColor, w => w.RootFolder, w => w.ServerRelativeUrl);
        await site.Web.RootFolder.LoadAsync(f => f.WelcomePage);
        var template = (site.Web.WebTemplate.ToUpperInvariant(), site.Web.WebTemplateConfiguration) switch
        {
            ("SITEPAGEPUBLISHING", "0") => "CommunicationSite",
            ("STS", "3") => "TeamSite",
            _ => throw new ArgumentException("The Golden Site must be a modern communication or non-group-connected team site.")
        };
        var alias = source.Segments.Last().TrimEnd('/');
        if (!SharePointManifest.Segment(alias)) throw new ArgumentException("Golden Site requires a URL-safe alias.");

        var current = Palette(site.Web.ThemeData);
        var available = await site.Web.GetBrandingManager().GetAvailableThemesAsync();
        var match = current.Count == 0
            ? UniquePrimaryTheme(available, site.Web.PrimaryColor)
            : available.FirstOrDefault(t => PaletteMatches(current, Palette(t.ThemeJson)) &&
                IsInverted(site.Web.ThemeData) == IsInverted(t.ThemeJson));
        var theme = match is null ? new Theme("inherit", null, null) :
            new Theme(match.IsCustomTheme ? "tenantExisting" : "siteBuiltIn", match.Name, null);

        var libraries = new List<Library>();
        await site.Web.Lists.LoadAsync(l => l.Title, l => l.RootFolder,
            l => l.TemplateType, l => l.EnableVersioning, l => l.Hidden);
        foreach (var list in site.Web.Lists.AsRequested())
        {
            ct.ThrowIfCancellationRequested();
            if (list.Hidden || list.TemplateType is not (ListTemplateType.DocumentLibrary or ListTemplateType.GenericList))
                continue;
            await list.RootFolder.LoadAsync(f => f.ServerRelativeUrl);
            var segment = Uri.UnescapeDataString(list.RootFolder.ServerRelativeUrl.TrimEnd('/').Split('/').Last());
            if (!SharePointManifest.Segment(segment)) continue;
            await list.RootFolder.Folders.LoadAsync(f => f.Name);
            libraries.Add(new Library(list.Title, segment, list.TemplateType.ToString(), list.EnableVersioning,
                list.RootFolder.Folders.AsRequested().Select(f => f.Name).Where(SharePointManifest.FolderName).ToArray()));
        }

        var links = new List<NavLink>();
        var siteBase = new Uri(site.Uri.AbsoluteUri.TrimEnd('/') + "/");
        foreach (var node in await site.Web.Navigation.TopNavigationBar.ToListAsync())
        {
            if (!Uri.TryCreate(siteBase, node.Url, out var uri) || uri.Scheme != Uri.UriSchemeHttps) continue;
            if (string.IsNullOrWhiteSpace(node.Title)) continue;
            links.Add(new NavLink(node.Title, node.IsExternal ? uri.AbsoluteUri :
                siteBase.IsBaseOf(uri) ? siteBase.MakeRelativeUri(uri).ToString() : uri.PathAndQuery + uri.Fragment,
                node.IsExternal));
        }

        var extensions = new List<Extension>();
        foreach (var scope in new[] { "Site", "Web" })
        {
            var collection = scope == "Site" ? site.Site.UserCustomActions : site.Web.UserCustomActions;
            await collection.LoadAsync(a => a.ClientSideComponentId, a => a.Location, a => a.ClientSideComponentProperties,
                a => a.Name, a => a.Title);
            foreach (var action in collection.AsRequested())
            {
                if (action.ClientSideComponentId == Guid.Empty || !SharePointManifest.ExtensionLocation(action.Location))
                    continue;
                extensions.Add(new Extension(string.IsNullOrWhiteSpace(action.Name) ? action.Title : action.Name,
                    action.ClientSideComponentId, action.Location, scope, PropertiesObject(action.ClientSideComponentProperties)));
            }
        }

        var pages = new List<Page>();
        foreach (var page in await site.Web.GetPagesAsync())
        {
            ct.ThrowIfCancellationRequested();
            var fileName = PageFileName(page);
            if (!string.IsNullOrEmpty(page.Folder) || fileName is null || !SharePointManifest.PageFileName(fileName) ||
                !SharePointManifest.PageLayout(page.LayoutType.ToString()))
                continue;
            var file = await page.GetPageFileAsync(f => f.Level);
            if (file?.Level != PublishedStatus.Published) continue;
            var sections = new List<Section>();
            foreach (var section in page.Sections.OrderBy(s => s.Order))
            {
                if (!SharePointManifest.SectionTemplate(section.Type.ToString())) continue;
                var webParts = new List<WebPart>();
                foreach (var control in section.Controls.OfType<IPageWebPart>())
                {
                    if (!Guid.TryParse(control.WebPartId, out var id) || id == Guid.Empty || control.InstanceId == Guid.Empty)
                        continue;
                    webParts.Add(new WebPart(control.InstanceId.ToString("D"), id, control.Title,
                        PropertiesObject(control.PropertiesJson), control.Column?.Order));
                }
                if (webParts.Count != 0) sections.Add(new Section($"section-{sections.Count + 1}", section.Type.ToString(), webParts.ToArray()));
            }
            pages.Add(new Page(fileName, page.LayoutType.ToString(),
                Same(site.Web.RootFolder.WelcomePage?.TrimStart('/'), $"sitepages/{fileName}"), sections.ToArray()));
        }

        var capture = new SharePointManifest("1.0", WorkloadType, site.Uri.AbsoluteUri.TrimEnd('/'), alias,
            site.Web.Title, template, (int)site.Web.Language, null, null, null, null, theme, libraries.ToArray(),
            new Navigation(links.DistinctBy(link => link.Url, StringComparer.OrdinalIgnoreCase).ToArray()),
            extensions.ToArray(), pages.ToArray(), null, null);
        var errors = capture.Validate();
        if (errors.Count > 0) throw new InvalidOperationException($"Captured site does not fit the manifest schema. {string.Join(" ", errors)}");
        return JsonSerializer.SerializeToElement(capture, SharePointManifest.Json);
    }

    private static JsonElement PropertiesObject(string? text)
    {
        using var document = JsonDocument.Parse(string.IsNullOrWhiteSpace(text) ? "{}" : text);
        if (document.RootElement.ValueKind != JsonValueKind.Object)
            throw new ArgumentException("SharePoint returned a component with invalid properties.");
        return document.RootElement.Clone();
    }
}
