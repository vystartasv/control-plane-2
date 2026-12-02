using System.Buffers;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml;
using System.Xml.Linq;

namespace M365Orchestrator.Workloads.SharePoint.TenantOperations;

public sealed record PackagePermission(string Resource, string Scope, string? AppId = null, string? ReplyUrl = null);

public sealed record PackageArtifact(Guid SolutionId, string Name, string Version, string Sha256, string StoragePath,
    bool SkipFeatureDeployment, IReadOnlyList<PackagePermission> PermissionRequests, bool RequiresApproval);

public sealed class SppkgStore(string rootPath, IEnumerable<string> allowedGraphScopes)
{
    public const int MaximumPackageBytes = 100 * 1024 * 1024;
    internal const string GraphAppId = "00000003-0000-0000-c000-000000000000";
    private const int MaximumManifestBytes = 1024 * 1024;
    private static readonly XNamespace AppManifest = "http://schemas.microsoft.com/sharepoint/2012/app/manifest";
    private readonly string root = Path.GetFullPath(rootPath);
    private readonly HashSet<string> allowedScopes = new(allowedGraphScopes, StringComparer.OrdinalIgnoreCase);

    public async Task<PackageArtifact> StoreAsync(Stream input, CancellationToken ct)
    {
        Directory.CreateDirectory(root);
        var stagingPath = Path.Combine(root, $".upload-{Guid.NewGuid():N}");
        try
        {
            PackageArtifact package;
            await using (var file = File.Open(stagingPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None))
            {
                var size = 0L;
                var buffer = ArrayPool<byte>.Shared.Rent(64 * 1024);
                try
                {
                    int count;
                    while ((count = await input.ReadAsync(buffer.AsMemory(), ct)) > 0)
                    {
                        size += count;
                        if (size > MaximumPackageBytes)
                            throw new InvalidDataException("The .sppkg upload exceeds 100 MiB.");
                        await file.WriteAsync(buffer.AsMemory(0, count), ct);
                    }
                }
                finally
                {
                    ArrayPool<byte>.Shared.Return(buffer);
                }

                file.Position = 0;
                var sha256 = Convert.ToHexStringLower(await SHA256.HashDataAsync(file, ct));
                file.Position = 0;
                package = Inspect(file, sha256);
            }

            ct.ThrowIfCancellationRequested();
            var finalPath = Path.Combine(root, package.StoragePath);
            try
            {
                File.Move(stagingPath, finalPath);
            }
            catch (IOException) when (File.Exists(finalPath))
            {
                // An identical upload may have published the content after inspection.
                await using var existing = File.OpenRead(finalPath);
                if (existing.Length > MaximumPackageBytes ||
                    !Convert.ToHexStringLower(await SHA256.HashDataAsync(existing, ct)).Equals(package.Sha256, StringComparison.Ordinal))
                    throw new InvalidDataException("Stored .sppkg content fails its SHA-256 check.");
            }

            return package;
        }
        finally
        {
            File.Delete(stagingPath);
        }
    }

    internal async Task<(PackageArtifact Artifact, byte[] Content)> ReadVerifiedAsync(PackageArtifact expected, CancellationToken ct)
    {
        if (expected.Sha256.Length != 64 || !expected.Sha256.All(Uri.IsHexDigit) ||
            expected.StoragePath != StorageName(expected.Sha256.ToLowerInvariant()))
            throw new InvalidDataException("Stored .sppkg metadata has an invalid content address.");

        await using var file = File.OpenRead(Path.Combine(root, expected.StoragePath));
        if (file.Length > MaximumPackageBytes)
            throw new InvalidDataException("The stored .sppkg exceeds 100 MiB.");
        var content = new byte[file.Length];
        await file.ReadExactlyAsync(content, ct);
        var sha256 = Convert.ToHexStringLower(SHA256.HashData(content));
        if (!sha256.Equals(expected.Sha256, StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("Stored .sppkg content fails its SHA-256 check.");

        using var archive = new MemoryStream(content, writable: false);
        var actual = Inspect(archive, sha256);
        if (actual.SolutionId != expected.SolutionId || actual.Version != expected.Version ||
            actual.SkipFeatureDeployment != expected.SkipFeatureDeployment)
            throw new InvalidDataException("Stored .sppkg content does not match its package metadata.");

        return (actual, content);
    }

    private PackageArtifact Inspect(Stream input, string sha256)
    {
        try
        {
            using var archive = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true);
            if (archive.Entries.Any(entry => entry.FullName.Contains('\\') || entry.FullName.StartsWith('/') ||
                    entry.FullName.Split('/').Any(segment => segment is "." or "..")))
                throw new InvalidDataException("The .sppkg contains a non-canonical archive member path.");
            var manifests = archive.Entries.Where(entry =>
                string.Equals(entry.FullName, "AppManifest.xml", StringComparison.OrdinalIgnoreCase)).ToArray();
            if (manifests.Length != 1 || manifests[0].FullName != "AppManifest.xml" || manifests[0].Length > MaximumManifestBytes)
                throw new InvalidDataException("The .sppkg must contain one root AppManifest.xml of at most 1 MiB.");

            using var content = manifests[0].Open();
            using var reader = XmlReader.Create(content, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                MaxCharactersInDocument = MaximumManifestBytes,
                XmlResolver = null
            });
            var app = XDocument.Load(reader).Root;
            if (app?.Name != AppManifest + "App" || (bool?)app.Attribute("IsClientSideSolution") != true)
                throw new InvalidDataException("AppManifest.xml must describe a SharePoint Framework client-side solution.");
            if (!Guid.TryParse((string?)app.Attribute("ProductID"), out var id) || id == Guid.Empty)
                throw new InvalidDataException("AppManifest.xml must declare a nonempty ProductID GUID.");
            if (!Version.TryParse((string?)app.Attribute("Version"), out var version) || version.Revision < 0)
                throw new InvalidDataException("AppManifest.xml must declare a four-part Version.");

            var requests = app.Descendants().Where(element =>
                element.Name.LocalName.Equals("WebApiPermissionRequest", StringComparison.OrdinalIgnoreCase))
                .Select(element =>
                {
                    if (element.Name != AppManifest + "WebApiPermissionRequest" ||
                        element.Parent?.Name != AppManifest + "WebApiPermissionRequests" || element.Parent.Parent != app)
                        throw new InvalidDataException("AppManifest.xml contains an invalid WebApiPermissionRequest.");
                    if (element.Elements().Any() || element.Attributes().Any(attribute =>
                            attribute.Name != "ResourceId" && attribute.Name != "Scope" &&
                            attribute.Name != "AppId" && attribute.Name != "ReplyUrl"))
                        throw new InvalidDataException("AppManifest.xml contains an unrecognized permission request format.");
                    return new PackagePermission(RequiredAttribute(element, "ResourceId"), RequiredAttribute(element, "Scope"),
                        (string?)element.Attribute("AppId"), (string?)element.Attribute("ReplyUrl"));
                }).ToArray();
            var unknownPermissionContent = app.Elements(AppManifest + "WebApiPermissionRequests")
                .Any(requests => requests.Elements().Any(request => request.Name != AppManifest + "WebApiPermissionRequest"));
            if (unknownPermissionContent)
                throw new InvalidDataException("AppManifest.xml contains an unrecognized permission request.");

            // Cross-tenant API provisioning metadata must always go through approval.
            var requiresApproval = requests.Any(request =>
                !request.Resource.Equals("Microsoft Graph", StringComparison.OrdinalIgnoreCase) ||
                !allowedScopes.Contains(request.Scope) || request.AppId is not null || request.ReplyUrl is not null);
            return new PackageArtifact(id, RequiredAttribute(app, "Name"), version.ToString(4), sha256, StorageName(sha256),
                (bool?)app.Attribute("SkipFeatureDeployment") ?? false, requests, requiresApproval);
        }
        catch (Exception e) when (e is XmlException or FormatException)
        {
            throw new InvalidDataException("The .sppkg contains an invalid AppManifest.xml.", e);
        }
    }

    private static string RequiredAttribute(XElement element, string name)
    {
        var value = ((string?)element.Attribute(name))?.Trim();
        return !string.IsNullOrEmpty(value) ? value : throw new InvalidDataException($"AppManifest.xml is missing {name}.");
    }

    private static string StorageName(string sha256) => $"{sha256}.sppkg";
}
