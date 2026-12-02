using System.Buffers.Text;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.Logging;
using Microsoft.IdentityModel.JsonWebTokens;
using Microsoft.IdentityModel.Tokens;

namespace M365Orchestrator.Infrastructure.Entra;

public sealed class EntraCredentials : IDisposable
{
    public const string LoginOrigin = "https://login.microsoftonline.com";
    public const string GraphOrigin = "https://graph.microsoft.com";
    public const string AssertionType = "urn:ietf:params:oauth:client-assertion-type:jwt-bearer";

    private readonly object sync = new();
    private readonly string defaultSlot;
    private readonly string? slotFile;
    private readonly IConfigurationSection settings;
    private readonly ILogger<EntraCredentials>? logger;
    private SigningCertificate? active;
    private bool rotationWarning;
    public string ClientId => Guid.TryParse(settings["ClientId"], out var clientId) && clientId != Guid.Empty
        ? clientId.ToString()
        : throw new InvalidOperationException("Entra:ClientId must be the application's GUID.");

    public EntraCredentials(IConfiguration configuration, ILogger<EntraCredentials>? logger = null)
    {
        settings = configuration.GetSection("Entra");
        this.logger = logger;
        defaultSlot = ParseSlot(settings["ActiveCertificateSlot"] ?? "Primary");
        slotFile = settings["ActiveCertificateSlotFile"];
    }

    internal string KeyId
    {
        get { lock (sync) return GetActive().KeyId; }
    }

    internal string KeyIdForSlot(string slot)
    {
        slot = ParseSlot(slot);
        lock (sync)
        {
            if (active?.Slot == slot) return GetActive().KeyId;
            using var candidate = LoadCertificate(slot).Certificate;
            return Base64Url.EncodeToString(SHA256.HashData(candidate.RawData));
        }
    }

    public string CreateAssertion(string audience) => Sign(audience).Assertion;

    internal string ActiveSlot { get { lock (sync) return GetActive().Slot; } }

    internal (X509Certificate2 Certificate, string KeyId) LoadCertificateForSlot(string slot)
    {
        var selected = LoadCertificate(ParseSlot(slot));
        return (selected.Certificate, selected.KeyId);
    }

    internal (string KeyId, string Assertion) Sign(string audience)
    {
        lock (sync)
        {
            var selected = GetActive();
            return (selected.KeyId, CreateAssertion(selected, audience));
        }
    }

    internal (string KeyId, string Assertion) Sign(string audience, string slot)
    {
        slot = ParseSlot(slot);
        lock (sync)
        {
            if (active?.Slot == slot) return (GetActive().KeyId, CreateAssertion(GetActive(), audience));
            var candidate = LoadCertificate(slot);
            try { return (candidate.KeyId, CreateAssertion(candidate, audience)); }
            finally { candidate.Certificate.Dispose(); }
        }
    }

    private string CreateAssertion(SigningCertificate selected, string audience)
    {
        var now = DateTimeOffset.UtcNow;
        var handler = new JsonWebTokenHandler();
        return handler.CreateToken(new SecurityTokenDescriptor
        {
            Issuer = ClientId,
            Audience = audience,
            IssuedAt = now.UtcDateTime,
            NotBefore = now.AddSeconds(-30).UtcDateTime,
            Expires = now.AddMinutes(5).UtcDateTime,
            Claims = new Dictionary<string, object> { ["sub"] = ClientId, ["jti"] = Guid.NewGuid().ToString("N") },
            AdditionalHeaderClaims = new Dictionary<string, object> { ["x5t#S256"] = selected.KeyId },
            SigningCredentials = new SigningCredentials(new X509SecurityKey(selected.Certificate),
                SecurityAlgorithms.RsaSsaPssSha256)
        });
    }

    public static string TokenEndpoint(string tenant) => $"{LoginOrigin}/{tenant}/oauth2/v2.0/token";

    private SigningCertificate GetActive()
    {
        try
        {
            var marker = slotFile;
            if (marker is not null && !File.Exists(marker) && File.Exists("/run/entra/active-slot"))
                marker = "/run/entra/active-slot";
            var slot = marker is null || !File.Exists(marker) ? defaultSlot : ParseSlot(File.ReadAllText(marker));
            if (active?.Slot != slot)
            {
                var certificate = LoadCertificate(slot);
                active?.Certificate.Dispose();
                active = certificate;
            }
            rotationWarning = false;
        }
        catch (Exception ex) when (active is not null
            && ex is IOException or UnauthorizedAccessException or CryptographicException or InvalidOperationException)
        {
            if (!rotationWarning)
                logger?.LogWarning("Entra certificate rotation could not load the selected slot ({ErrorType}). "
                    + "The last valid certificate remains active.", ex.GetType().Name);
            rotationWarning = true;
        }

        CheckValidity(active.Certificate);
        return active;
    }

    private SigningCertificate LoadCertificate(string slot)
    {
        var basename = $"{settings["CertificateDirectory"] ?? "/run/secrets"}/entra_cert_{slot.ToLowerInvariant()}";
        var certPath = settings[$"{slot}CertificatePath"] ?? $"{basename}.pfx";
        var passPath = settings[$"{slot}PasswordPath"] ?? $"{basename}_pass";
        var secretBase = $"/run/entra/entra_cert_{slot.ToLowerInvariant()}";
        if (!File.Exists(certPath) && File.Exists(secretBase + ".pfx"))
        {
            certPath = secretBase + ".pfx";
            passPath = secretBase + "_pass";
        }
        var password = settings[$"{slot}Password"] ?? File.ReadAllText(passPath).TrimEnd('\r', '\n');
        var cert = X509CertificateLoader.LoadPkcs12FromFile(certPath, password, X509KeyStorageFlags.EphemeralKeySet);
        try
        {
            CheckValidity(cert);
            using var key = cert.GetRSAPrivateKey();
            if (key is null || key.KeySize < 2048)
                throw new InvalidOperationException("The selected Entra certificate needs an RSA private key of at least 2048 bits.");
            return new SigningCertificate(slot, Base64Url.EncodeToString(SHA256.HashData(cert.RawData)), cert);
        }
        catch
        {
            cert.Dispose();
            throw;
        }
    }

    private static string ParseSlot(string value) => value.Trim().ToUpperInvariant() switch
    {
        "PRIMARY" => "Primary",
        "SECONDARY" => "Secondary",
        _ => throw new InvalidOperationException("Select Primary or Secondary for the active Entra certificate slot.")
    };

    private static void CheckValidity(X509Certificate2 cert)
    {
        var now = DateTimeOffset.UtcNow;
        if (now < cert.NotBefore.ToUniversalTime() || now >= cert.NotAfter.ToUniversalTime())
            throw new InvalidOperationException("The selected Entra certificate is outside its validity period.");
    }

    public void Dispose()
    {
        lock (sync)
        {
            active?.Certificate.Dispose();
            active = null;
        }
    }

    private sealed record SigningCertificate(string Slot, string KeyId, X509Certificate2 Certificate);
}
