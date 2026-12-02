using System.Security.Cryptography;
using System.Text.Json;

namespace M365Orchestrator.Domain;

public static class ManifestIdentity
{
    public static string Hash(JsonElement spec)
    {
        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer))
            WriteCanonical(spec, writer);
        return Convert.ToHexStringLower(SHA256.HashData(buffer.GetBuffer().AsSpan(0, (int)buffer.Length)));
    }

    private static void WriteCanonical(JsonElement value, Utf8JsonWriter writer)
    {
        switch (value.ValueKind)
        {
            case JsonValueKind.Object:
                writer.WriteStartObject();
                var names = new HashSet<string>(StringComparer.Ordinal);
                foreach (var prop in value.EnumerateObject().OrderBy(p => p.Name, StringComparer.Ordinal))
                {
                    if (!names.Add(prop.Name))
                        throw new ArgumentException("Manifest contains duplicate property names.");
                    writer.WritePropertyName(prop.Name);
                    WriteCanonical(prop.Value, writer);
                }
                writer.WriteEndObject();
                break;
            case JsonValueKind.Array:
                writer.WriteStartArray();
                foreach (var item in value.EnumerateArray())
                    WriteCanonical(item, writer);
                writer.WriteEndArray();
                break;
            default:
                value.WriteTo(writer);
                break;
        }
    }

    public static Uri SharePointSite(string input, string tenantRoot)
    {
        if (!Uri.TryCreate(tenantRoot, UriKind.Absolute, out var root)
            || !Uri.TryCreate(input, UriKind.Absolute, out var uri)
            || uri.Scheme != Uri.UriSchemeHttps || !uri.IsDefaultPort
            || uri.IdnHost != root.IdnHost || uri.UserInfo.Length != 0
            || uri.Query.Length != 0 || uri.Fragment.Length != 0
            || uri.AbsolutePath.Contains('%') || input.Contains('\\'))
            throw new ArgumentException("Use an HTTPS site URL on the enrolled SharePoint hostname.");
        return new Uri(uri.GetLeftPart(UriPartial.Path).TrimEnd('/'));
    }
}

public sealed record PackageJobInput(Guid PackageId);
public sealed record CaptureJobInput(string SiteUrl);
public sealed record ManifestJobInput(string DesiredHash);
public sealed record RolloutJobInput(Guid PackageId, Guid[][] TenantIds, double FailureThreshold);
public sealed record RolloutProgress(int RingIndex, Guid[] Children, string Status, double? FailureRate = null);
