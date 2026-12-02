using System.Text.Json;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Web;
using M365Orchestrator.Workloads.SharePoint;
using Microsoft.EntityFrameworkCore;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class WorkspaceTemplateTests
{
    private static SharePointWorkloadProvider Provider() => new(new SharePointContexts(null!, null!),
        new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>().UseNpgsql("Host=localhost;Database=unused").Options));

    [Fact]
    public async Task BuiltInTemplatesProduceValidSharePointManifests()
    {
        var provider = Provider();
        foreach (var template in WorkspaceTemplates.All)
        {
            var prototype = WorkspaceTemplates.BuildPrototype(template);
            var result = await provider.ValidateManifestAsync(prototype, default);
            Assert.True(result.IsValid, $"{template.Id}: {string.Join(" ", result.Errors)}");
        }
    }

    [Fact]
    public async Task DepartmentTemplateBuildsHeroAndQuickLinksForRequestedSite()
    {
        var template = Assert.Single(WorkspaceTemplates.All, item => item.Id == "department-hub");
        var prototype = WorkspaceTemplates.BuildPrototype(template);
        var entity = new WorkspaceTemplate
        {
            Slug = template.Id,
            ParameterSchemaJson = JsonSerializer.Serialize(new { prefix = template.Prefix, reviewDays = template.ReviewDays }),
            ManifestTemplateJson = prototype.GetRawText()
        };
        var tenant = new Tenant { SpoRootUrl = "https://contoso.sharepoint.com" };
        var manifest = WorkspaceTemplates.Build(entity, tenant,
            new WorkspaceRequestInput(tenant.Id, template.Id, "Operations", "DEPT-OPS", "owner@contoso.com",
                "backup@contoso.com", null, null, null));
        var validation = await Provider().ValidateManifestAsync(manifest, default);
        Assert.True(validation.IsValid, string.Join(" ", validation.Errors));
        var parts = manifest.GetProperty("pages")[0].GetProperty("sections")[0].GetProperty("webParts");
        Assert.Equal("Home.aspx", manifest.GetProperty("pages")[0].GetProperty("pageName").GetString());
        Assert.Contains(parts.EnumerateArray(), part => part.GetProperty("webPartId").GetString()
            == "c4bd7b2f-7b6e-4599-8485-16504575f590");
        Assert.Contains(parts.EnumerateArray(), part => part.GetProperty("webPartId").GetString()
            == "c70391ea-0b10-4ee9-b2b4-006d3fcad0cd");
        Assert.Contains("https://contoso.sharepoint.com/sites/DEPT-OPS/Department_Documents",
            manifest.GetRawText(), StringComparison.Ordinal);
    }
}
