using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;

namespace M365Orchestrator.Web;

internal static class WorkspaceTemplates
{
    internal sealed record Template(string Id, string Name, string Summary, bool RequiresApproval,
        string Prefix, string SiteTemplate, string? Sharing, int ReviewDays, object[] Libraries);

    internal static readonly Template[] All =
    [
        new("project-room", "Project Workspace", "Internal project site with starter folders and a 180-day review.",
            false, "PRJ-", "CommunicationSite", "Disabled", 180,
            [new { title = "Project Documents", urlSegment = "Project_Documents", template = "DocumentLibrary", enableVersioning = true, folders = new[] { "01_Charter", "02_Design", "03_Deliverables" } }]),
        new("client-portal", "External Client Room", "Guest-enabled workspace that requires operator approval.",
            true, "CLIENT-", "CommunicationSite", "ExistingExternalUserSharingOnly", 90,
            [new { title = "Client Shared", urlSegment = "Client_Shared", template = "DocumentLibrary", enableVersioning = true, folders = Array.Empty<string>() },
             new { title = "Internal Working", urlSegment = "Internal_Working", template = "DocumentLibrary", enableVersioning = true, folders = Array.Empty<string>() }]),
        new("department-hub", "Department Landing Hub", "Department communication site with inherited tenant theme.",
            false, "DEPT-", "CommunicationSite", "Disabled", 365,
            [new { title = "Department Documents", urlSegment = "Department_Documents", template = "DocumentLibrary", enableVersioning = true, folders = Array.Empty<string>() }]),
        new("blank-governed", "Standard Governed Site", "Minimal site with owner and lifecycle tracking.",
            false, "GOV-", "CommunicationSite", "Disabled", 180, [])
    ];

    internal static async Task SeedAsync(OrchestratorDb db, CancellationToken ct)
    {
        foreach (var item in All)
        {
            var prototype = BuildPrototype(item);
            var parameterSchema = JsonSerializer.Serialize(new { prefix = item.Prefix, reviewDays = item.ReviewDays });
            var manifest = prototype.GetRawText();
            await db.Database.ExecuteSqlInterpolatedAsync($"""
                INSERT INTO workspace_templates
                    (tenant_id, workload_type, slug, name, description, category, requires_approval,
                     parameter_schema_json, manifest_template_json)
                VALUES (NULL, 'sharepoint', {item.Id}, {item.Name}, {item.Summary}, 'General',
                    {item.RequiresApproval}, CAST({parameterSchema} AS jsonb), CAST({manifest} AS jsonb))
                ON CONFLICT (slug) WHERE tenant_id IS NULL DO UPDATE
                SET name = EXCLUDED.name, description = EXCLUDED.description,
                    requires_approval = EXCLUDED.requires_approval,
                    parameter_schema_json = EXCLUDED.parameter_schema_json,
                    manifest_template_json = EXCLUDED.manifest_template_json,
                    is_enabled = true, updated_at = now()
                """, ct);
        }
    }

    internal static JsonElement Build(WorkspaceTemplate template, Tenant tenant, WorkspaceRequestInput input)
    {
        var siteUrl = $"{tenant.SpoRootUrl.TrimEnd('/')}/sites/{input.Alias}";
        var templateJson = template.ManifestTemplateJson.Replace(
            "https://placeholder.sharepoint.com/sites/placeholder", siteUrl, StringComparison.Ordinal);
        var manifest = JsonNode.Parse(templateJson)!.AsObject();
        manifest["siteUrl"] = siteUrl;
        manifest["siteAlias"] = input.Alias;
        manifest["title"] = input.Title.Trim();
        if (manifest["lifecycle"] is JsonObject lifecycle)
            lifecycle["reviewDueAt"] = DateTimeOffset.UtcNow.AddDays(ReviewDays(template)).ToString("O");
        if (manifest["accessControl"] is JsonObject access)
            access["owners"] = JsonSerializer.SerializeToNode(new[] { input.Owner, input.BackupOwner }
                .Where(owner => !string.IsNullOrWhiteSpace(owner))
                .Select(owner => new { upnOrEntraId = owner!.Trim(), principalType = "User" }));
        if (Guid.TryParse(input.HubSiteId, out var hubId) && hubId != Guid.Empty)
            manifest["hub"] = JsonSerializer.SerializeToNode(new { hubSiteId = hubId, action = "Join" });
        if (input.ThemeName is { Length: > 0 } themeName
            && (input.ThemeMode is "tenantExisting" or "siteBuiltIn"))
            manifest["theme"] = JsonSerializer.SerializeToNode(new { mode = input.ThemeMode, name = themeName });
        return JsonSerializer.SerializeToElement(manifest);
    }

    internal static int ReviewDays(WorkspaceTemplate template)
    {
        try
        {
            using var schema = JsonDocument.Parse(template.ParameterSchemaJson);
            return schema.RootElement.TryGetProperty("reviewDays", out var days) && days.TryGetInt32(out var value)
                ? Math.Clamp(value, 1, 3650) : 180;
        }
        catch (JsonException) { return 180; }
    }

    internal static string Prefix(WorkspaceTemplate template)
    {
        try
        {
            using var schema = JsonDocument.Parse(template.ParameterSchemaJson);
            return schema.RootElement.TryGetProperty("prefix", out var prefix) && prefix.ValueKind == JsonValueKind.String
                ? prefix.GetString() ?? "" : "";
        }
        catch (JsonException) { return ""; }
    }

    internal static JsonElement BuildPrototype(Template template)
    {
        var owners = new[]
        {
            new { upnOrEntraId = "owner@example.com", principalType = "User" },
            new { upnOrEntraId = "backup@example.com", principalType = "User" }
        };
        var siteUrl = "https://placeholder.sharepoint.com/sites/placeholder";
        var isClientPortal = template.Id == "client-portal";
        var extensions = isClientPortal ? new[]
        {
            new
            {
                name = "M365 Client Branding Header",
                clientSideComponentId = Guid.Parse("b5aa009b-a5a0-491a-91c4-63af6a6bd17f"),
                location = "ClientSideExtension.ApplicationCustomizer", scope = "Web",
                properties = JsonSerializer.SerializeToElement(new
                {
                    title = "Client workspace", subtitle = "A shared space for your project team"
                })
            }
        } : [];
        var packages = isClientPortal ? new[]
        {
            new { solutionId = Guid.Parse("5faf6572-bf17-4050-8319-55c05bda365f"), minVersion = "1.0.0.0", installOnSite = true }
        } : [];
        var pages = template.Id == "department-hub" ? new[]
        {
            new
            {
                pageName = "Home.aspx", layoutType = "Home", promoteAsHomePage = true,
                sections = new[]
                {
                    new
                    {
                        sectionKey = "department-overview", zoneTemplate = "OneColumnFullWidth",
                        webParts = new object[]
                        {
                            new
                            {
                                instanceKey = "department-hero", webPartId = Guid.Parse("c4bd7b2f-7b6e-4599-8485-16504575f590"),
                                title = "Department overview",
                                properties = JsonSerializer.SerializeToElement(new
                                {
                                    heroLayoutThreshold = 640, carouselLayoutMaxWidth = 639, layoutCategory = 2, layout = 1,
                                    content = new[] { new { id = "a53e698f-def0-400e-90cb-f1098272c322", type = "UrlLink", color = 4,
                                        description = "Department documents and shared resources.", showDescription = true, showTitle = true,
                                        showCallToAction = true, callToActionText = "Browse department documents", title = "Department overview",
                                        link = siteUrl + "/Department_Documents", imageDisplayOption = 1, isDefaultImage = true,
                                        isDefaultImageLoaded = true, isCustomImageLoaded = false, showFeatureText = false, alternateText = "" } },
                                    isFullWidth = true
                                })
                            },
                            new
                            {
                                instanceKey = "department-quick-links", webPartId = Guid.Parse("c70391ea-0b10-4ee9-b2b4-006d3fcad0cd"),
                                title = "Department quick links",
                                properties = JsonSerializer.SerializeToElement(new
                                {
                                    items = new[] { new { sourceItem = new { itemType = 2, fileExtension = "", progId = "",
                                            url = siteUrl + "/Department_Documents", title = "Department Documents", description = "" },
                                        thumbnailType = 2, id = 1, fabricReactIcon = new { iconName = "Library" } } },
                                    isMigrated = true, layoutId = "Button", shouldShowThumbnail = false,
                                    buttonLayoutOptions = new { showDescription = false, buttonTreatment = 2, iconPositionType = 2,
                                        textAlignmentVertical = 2, textAlignmentHorizontal = 2, linesOfText = 2 },
                                    listLayoutOptions = new { showDescription = false, showIcon = true },
                                    waffleLayoutOptions = new { iconSize = 1, onlyShowThumbnail = false },
                                    hideWebPartWhenEmpty = false, dataProviderId = "QuickLinks"
                                })
                            }
                        }
                    }
                }
            }
        } : [];
        return JsonSerializer.SerializeToElement(new
        {
            schemaVersion = "1.1", workloadType = "sharepoint",
            siteUrl = "https://placeholder.sharepoint.com/sites/placeholder", siteAlias = "placeholder",
            namingPolicy = new { prefix = template.Prefix, autoResolveCollision = true },
            title = template.Name, template = template.SiteTemplate, lcid = 1033,
            lifecycle = new { lockState = "Unlock", reviewDueAt = DateTimeOffset.UtcNow.AddDays(template.ReviewDays), archiveOnExpiry = false },
            accessControl = new { sharingCapability = template.Sharing, owners, enforceMinimumOwners = true, minimumOwners = 2 },
            theme = new { mode = "inherit" }, libraries = template.Libraries, pages, extensions, packages
        });
    }
}

internal sealed record WorkspaceRequestInput(Guid TenantId, string TemplateId, string Title, string Alias,
    string Owner, string? BackupOwner, string? HubSiteId, string? ThemeMode, string? ThemeName);
