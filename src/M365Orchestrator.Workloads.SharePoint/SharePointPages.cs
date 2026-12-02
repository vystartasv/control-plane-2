using System.Security.Cryptography;
using System.Text;
using PnP.Core.Model.SharePoint;
using PnP.Core.Services;
using M365Orchestrator.Domain;

namespace M365Orchestrator.Workloads.SharePoint;

public sealed partial class SharePointWorkloadProvider
{
    private static async Task ReconcilePagesAsync(PnPContext site, Page[] pages, bool apply, List<Change> changes,
        CancellationToken ct)
    {
        if (pages.Length == 0) return;
        await site.Web.LoadAsync(w => w.RootFolder, w => w.ServerRelativeUrl);
        await site.Web.RootFolder.LoadAsync(folder => folder.WelcomePage);
        var homePage = site.Web.RootFolder.WelcomePage;
        foreach (var desired in pages)
        {
            ct.ThrowIfCancellationRequested();
            var target = $"{site.Uri.AbsoluteUri.TrimEnd('/')}/SitePages/{desired.PageName}";
            var found = (await site.Web.GetPagesAsync(desired.PageName))
                .Where(p => string.IsNullOrEmpty(p.Folder) && Same(PageFileName(p), desired.PageName)).ToArray();
            if (found.Length > 1) throw new ArgumentException("More than one modern page matches the manifest.");
            var page = found.SingleOrDefault();
            var isNew = page is null;
            var pending = new List<Change>();
            var layout = Enum.Parse<PageLayoutType>(desired.LayoutType);
            if (isNew)
            {
                var filePath = $"{site.Web.ServerRelativeUrl.TrimEnd('/')}/SitePages/{desired.PageName}";
                if (await site.Web.GetFileByServerRelativeUrlOrDefaultAsync(filePath, f => f.Name) is not null)
                    throw new ArgumentException("An existing file occupies the requested modern page URL.");
                Record(pending, "page", "create", target, after: new { desired.LayoutType });
                page = await site.Web.NewPageAsync(layout);
                page.PageTitle = Path.GetFileNameWithoutExtension(desired.PageName);
            }
            else if (page!.LayoutType != layout)
                throw new ArgumentException("The existing modern page has a different layout type.");

            var currentPage = page!;
            var managedSections = new HashSet<ICanvasSection>();
            IEnumerable<IPageComponent>? components = null;
            foreach (var section in desired.Sections ?? [])
            {
                ct.ThrowIfCancellationRequested();
                var parts = section.WebParts ?? [];
                var ids = parts.Select(part => PartId(desired.PageName, part.InstanceKey)).ToHashSet();
                var matches = currentPage.Controls.Where(control => ids.Contains(control.InstanceId)).ToArray();
                var matchingSections = matches.Select(control => control.Section).Distinct().ToArray();
                if (matchingSections.Length > 1)
                    throw new ArgumentException("Managed web parts for one section are spread across multiple sections.");
                var existing = matchingSections.SingleOrDefault();
                var template = Enum.Parse<CanvasSectionTemplate>(section.ZoneTemplate);
                if (existing is not null && (!managedSections.Add(existing) || existing.Type != template))
                    throw new ArgumentException("A managed page section has conflicting layout or placement.");
                if (existing is null)
                {
                    Record(pending, "pageSection", "create", target, after: new { section.SectionKey, section.ZoneTemplate });
                    if (apply)
                    {
                        var nextOrder = currentPage.Sections.Select(s => s.Order).DefaultIfEmpty(0).Max() + 1;
                        currentPage.AddSection(template, nextOrder);
                        existing = currentPage.Sections.Single(s => s.Order == nextOrder);
                        managedSections.Add(existing);
                    }
                }
                foreach (var part in parts)
                {
                    var id = PartId(desired.PageName, part.InstanceKey);
                    var existingControl = matches.SingleOrDefault(control => control.InstanceId == id);
                    var webPart = existingControl as IPageWebPart;
                    var column = part.Column ?? 1;
                    if (existingControl is not null &&
                        (webPart is null || !Guid.TryParse(webPart.WebPartId, out var def) || def != part.WebPartId ||
                         webPart.Column?.Order != column))
                        throw new ArgumentException("A managed web-part identity is occupied by an incompatible control.");

                    if (webPart is not null && JsonMatches(webPart.PropertiesJson, part.Properties) &&
                        (part.Title is null || webPart.Title == part.Title)) continue;

                    if (apply && webPart is null)
                    {
                        components ??= await currentPage.AvailablePageComponentsAsync();
                        var component = components.FirstOrDefault(c => Guid.TryParse(c.Id, out var guid) && guid == part.WebPartId)
                            ?? throw new ArgumentException($"Web part {part.WebPartId:D} is unavailable on the site.");
                        webPart = currentPage.NewWebPart(component);
                        webPart.InstanceId = id;
                        var targetColumn = existing?.Columns.FirstOrDefault(c => c.Order == column)
                            ?? throw new ArgumentException("The desired column does not exist in the managed section.");
                        currentPage.AddControl(webPart, targetColumn);
                    }
                    if (apply && webPart is not null)
                    {
                        if (part.Title is not null) webPart.Title = part.Title;
                        webPart.PropertiesJson = part.Properties.GetRawText();
                    }
                    Record(pending, "webPart", existingControl is null ? "create" : "update", target,
                        after: new { part.InstanceKey, part.WebPartId, part.Title });
                }
            }

            var changed = pending.Count != 0;
            var promote = desired.PromoteAsHomePage && !Same(homePage?.TrimStart('/'), $"sitepages/{desired.PageName}");
            if (!isNew && (changed || promote || (desired.Sections?.Length ?? 0) > 0))
            {
                var file = await currentPage.GetPageFileAsync(f => f.CheckOutType, f => f.Level);
                if (file is null || file.CheckOutType != CheckOutType.None || file.Level != PublishedStatus.Published)
                    throw new ArgumentException("A managed page has unpublished changes or is checked out. Publish or resolve the draft before reconciling.");
            }
            if (changed)
            {
                if (apply) await currentPage.SaveAsync(desired.PageName);
                changes.AddRange(pending);
                if (apply) await currentPage.PublishAsync();
                Record(changes, "pagePublish", "update", target);
            }
            if (promote)
            {
                if (apply) await currentPage.PromoteAsHomePageAsync();
                Record(changes, "homePage", "update", target, homePage, desired.PageName);
            }
        }
    }

    private static Guid PartId(string pageName, string key)
    {
        // Captured explicit instance IDs support replay to the source page. Friendly keys are stable
        // across retries and cannot collide with unmanaged SharePoint IDs under normal operation.
        if (Guid.TryParseExact(key, "D", out var existing) && existing != Guid.Empty) return existing;
        var bytes = SHA256.HashData(Encoding.UTF8.GetBytes($"m365-orchestrator:page:{pageName.ToLowerInvariant()}:{key.ToLowerInvariant()}"));
        bytes[6] = (byte)((bytes[6] & 0x0f) | 0x80);
        bytes[8] = (byte)((bytes[8] & 0x3f) | 0x80);
        return new Guid(bytes.AsSpan(0, 16), bigEndian: true);
    }

    private static string? PageFileName(IPage page) =>
        page.PageListItem?.Values.TryGetValue("FileLeafRef", out var value) == true ? value?.ToString() : null;
}
