using System.IO.Compression;
using System.Text;
using M365Orchestrator.Domain;
using M365Orchestrator.Workloads.SharePoint.TenantOperations;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class SppkgStoreTests : IDisposable
{
    private static readonly Guid SolutionId = new("841cd609-d821-468d-a6e4-2d207b966cd8");
    private readonly string directory = Path.Combine(Path.GetTempPath(), $"sppkg-test-{Guid.NewGuid():N}");

    [Fact]
    public async Task StoresARealisticPackageOnceAndReadsGraphPermissions()
    {
        var store = new SppkgStore(directory, ["User.ReadBasic.All"]);
        using var package = Zip(Manifest("""<WebApiPermissionRequest ResourceId="Microsoft Graph" Scope="User.ReadBasic.All" />"""));
        var first = await store.StoreAsync(package, default);
        package.Position = 0;
        var second = await store.StoreAsync(package, default);
        Assert.Equal(SolutionId, first.SolutionId);
        Assert.Equal("sample-solution", first.Name);
        Assert.Equal("1.2.0.0", first.Version);
        Assert.True(first.SkipFeatureDeployment);
        Assert.False(first.RequiresApproval);
        Assert.Equal(new PackagePermission("Microsoft Graph", "User.ReadBasic.All"), Assert.Single(first.PermissionRequests));
        Assert.Equal(first.Sha256, second.Sha256);
        Assert.Equal(Path.Combine(directory, first.StoragePath), Assert.Single(Directory.GetFiles(directory)));
    }

    [Theory]
    [InlineData("""<WebApiPermissionRequest ResourceId="Microsoft Graph" Scope="Directory.Read.All" />""")]
    [InlineData("""<WebApiPermissionRequest ResourceId="Custom API" Scope="User.ReadBasic.All" />""")]
    [InlineData("""<WebApiPermissionRequest ResourceId="Microsoft Graph" Scope="User.ReadBasic.All" AppId="other-app" ReplyUrl="https://example.invalid/reply" />""")]
    public async Task GatesPermissionsOutsideTheExactGraphAllowlist(string permission)
    {
        var store = new SppkgStore(directory, ["User.ReadBasic.All"]);
        using var package = Zip(Manifest(permission));
        Assert.True((await store.StoreAsync(package, default)).RequiresApproval);
    }

    [Fact]
    public async Task DeploymentReappliesTheCurrentPermissionPolicyAndChecksTheStoredHash()
    {
        var originalStore = new SppkgStore(directory, ["User.ReadBasic.All"]);
        using var package = Zip(Manifest("""<WebApiPermissionRequest ResourceId="Microsoft Graph" Scope="User.ReadBasic.All" />"""));
        var artifact = await originalStore.StoreAsync(package, default);
        Assert.False(artifact.RequiresApproval);

        // No network service is reached while approval is missing or package integrity fails.
        var operations = new SharePointTenantOperations(null!, null!, new SppkgStore(directory, []), Guid.Empty, null!);
        var tenant = new TenantContext(Guid.NewGuid(), Guid.NewGuid(), "", "");
        var gated = await operations.DeployAsync(tenant, artifact, approved: false, default);
        Assert.Equal("skip", gated.Action);
        Assert.Equal("awaiting_approval", gated.Diff!.Value.GetProperty("reason").GetString());

        await File.WriteAllTextAsync(Path.Combine(directory, artifact.StoragePath), "changed");
        await Assert.ThrowsAsync<InvalidDataException>(() => operations.DeployAsync(tenant, artifact, approved: true, default));
    }

    [Fact]
    public async Task RejectsDuplicateManifestsAndExternalEntitiesWithoutLeavingAnArtifact()
    {
        var store = new SppkgStore(directory, []);
        using var duplicate = Zip(Manifest(), "appmanifest.xml");
        using var dtd = Zip("""<!DOCTYPE App [<!ENTITY external SYSTEM "file:///tmp/forbidden">]>""" + Manifest());
        await Assert.ThrowsAsync<InvalidDataException>(() => store.StoreAsync(duplicate, default));
        await Assert.ThrowsAsync<InvalidDataException>(() => store.StoreAsync(dtd, default));
        Assert.Empty(Directory.GetFiles(directory));
    }

    private static string Manifest(string permissions = "") => $$"""
        <App xmlns="http://schemas.microsoft.com/sharepoint/2012/app/manifest"
             Name="sample-solution" ProductID="{{SolutionId}}" Version="1.2.0.0"
             IsClientSideSolution="true" SkipFeatureDeployment="true">
          <Properties><Title>Sample solution</Title></Properties>
          <WebApiPermissionRequests>{{permissions}}</WebApiPermissionRequests>
        </App>
        """;

    private static MemoryStream Zip(string xml, string? duplicate = null)
    {
        var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            AddManifest(archive, "AppManifest.xml", xml);
            if (duplicate != null)
                AddManifest(archive, duplicate, xml);
        }

        stream.Position = 0;
        return stream;
    }

    private static void AddManifest(ZipArchive archive, string name, string xml)
    {
        using var writer = new StreamWriter(archive.CreateEntry(name).Open(), Encoding.UTF8);
        writer.Write(xml);
    }

    public void Dispose()
    {
        if (Directory.Exists(directory))
            Directory.Delete(directory, recursive: true);
    }
}
