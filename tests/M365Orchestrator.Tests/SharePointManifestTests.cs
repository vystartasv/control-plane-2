using System.Text.Json;
using System.Text.Json.Nodes;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Workloads.SharePoint;
using Microsoft.EntityFrameworkCore;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class SharePointManifestTests
{
    private static SharePointWorkloadProvider Provider() => new(new SharePointContexts(null!, null!),
        new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>().UseNpgsql("Host=localhost;Database=unused").Options));

    private const string Workspace = """
        {
          "schemaVersion": "1.0",
          "workloadType": "sharepoint",
          "siteUrl": "https://contoso.sharepoint.com/sites/alpha",
          "siteAlias": "alpha",
          "title": "Project Alpha",
          "template": "CommunicationSite",
          "theme": { "mode": "siteBuiltIn", "name": "Teal" },
          "libraries": [
            { "title": "Deliverables", "urlSegment": "Deliverables", "template": "DocumentLibrary" }
          ],
          "pages": [
            {
              "pageName": "Home.aspx",
              "layoutType": "Home",
              "sections": [
                {
                  "sectionKey": "overview",
                  "zoneTemplate": "OneColumn",
                  "webParts": [
                    {
                      "instanceKey": "welcome",
                      "webPartId": "3cd61d31-6a3a-4e6d-869a-9576df5abbc7",
                      "properties": { "heading": "Welcome" }
                    }
                  ]
                }
              ]
            }
          ]
        }
        """;

    [Fact]
    public async Task SupportsSharePointVersionOneManifest()
    {
        var result = await Provider().ValidateManifestAsync(JsonSerializer.Deserialize<JsonElement>(Workspace), default);
        Assert.True(result.IsValid, string.Join(" ", result.Errors));
    }

    [Fact]
    public async Task SupportsV11QuotasAndSensitivityLabel()
    {
        var input = JsonNode.Parse(Workspace)!;
        input["schemaVersion"] = "1.1";
        input["quotas"] = new JsonObject { ["storageMaxMb"] = 102400, ["storageWarningMb"] = 81920 };
        input["compliance"] = new JsonObject { ["sensitivityLabelId"] = "3cd61d31-6a3a-4e6d-869a-9576df5abbc7" };

        var result = await Provider().ValidateManifestAsync(JsonSerializer.SerializeToElement(input), default);

        Assert.True(result.IsValid, string.Join(" ", result.Errors));
    }

    [Fact]
    public async Task RejectsInvalidV11QuotaRanges()
    {
        var input = JsonNode.Parse(Workspace)!;
        input["schemaVersion"] = "1.1";
        input["quotas"] = new JsonObject { ["storageMaxMb"] = 100, ["storageWarningMb"] = 101 };

        var result = await Provider().ValidateManifestAsync(JsonSerializer.SerializeToElement(input), default);

        Assert.False(result.IsValid);
        Assert.Contains(result.Errors, error => error.Contains("storageWarningMb", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("https://contoso.sharepoint.com/sites/alpha/subsite")]
    [InlineData("https://contoso.sharepoint.com.example.org/sites/alpha")]
    [InlineData("https://contoso.sharepoint.com/sites/different-alias")]
    [InlineData("https://contoso.sharepoint.com:8443/sites/alpha")]
    public async Task RejectsInvalidWorkspaceUrl(string url)
    {
        var input = JsonNode.Parse(Workspace)!;
        input["siteUrl"] = url;
        var result = await Provider().ValidateManifestAsync(JsonSerializer.SerializeToElement(input), default);
        Assert.False(result.IsValid);
    }

    [Fact]
    public async Task RejectsDuplicateManagedPartIdentityAcrossSections()
    {
        var input = JsonNode.Parse(Workspace)!;
        var sections = input["pages"]![0]!["sections"]!.AsArray();
        var second = sections[0]!.DeepClone();
        second["sectionKey"] = "second";
        sections.Add(second);
        var result = await Provider().ValidateManifestAsync(JsonSerializer.SerializeToElement(input), default);
        Assert.False(result.IsValid);
    }

    [Fact]
    public async Task RejectsCaptureOutsideTheConnectedTenantBeforeOpeningSharePoint()
    {
        var tenant = new TenantContext(Guid.NewGuid(), Guid.NewGuid(),
            "https://contoso.sharepoint.com", "https://contoso-admin.sharepoint.com");

        await Assert.ThrowsAsync<ArgumentException>(() => Provider().CaptureStateAsync(tenant,
            "https://other.sharepoint.com/sites/alpha", default));
    }
}
