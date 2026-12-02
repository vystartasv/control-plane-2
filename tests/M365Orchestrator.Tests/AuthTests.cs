using System.Buffers.Text;
using System.Net;
using System.Net.Http.Headers;
using System.Security.Claims;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Text.Json;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.AspNetCore.Authorization;
using Microsoft.AspNetCore.Identity;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Options;
using Microsoft.IdentityModel.JsonWebTokens;
using Microsoft.IdentityModel.Tokens;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure.Entra;
using M365Orchestrator.Web.Auth;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class AuthTests
{
    private static readonly Guid HomeTenant = Guid.NewGuid();
    private static readonly Guid OperatorId = Guid.NewGuid();
    private static readonly Guid OperatorGroup = Guid.NewGuid();

    [Fact]
    public void LocalPasswordPolicyAcceptsLongPasswordManagerPasswordsWithoutCompositionRules()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddEntraWebAuth(Config());
        using var provider = services.BuildServiceProvider();
        var password = provider.GetRequiredService<IOptions<IdentityOptions>>().Value.Password;

        Assert.Equal(14, password.RequiredLength);
        Assert.False(password.RequireDigit);
        Assert.False(password.RequireLowercase);
        Assert.False(password.RequireUppercase);
        Assert.False(password.RequireNonAlphanumeric);
        Assert.True("XZ7j8wadFu3Ad5a".Length >= password.RequiredLength);
    }

    [Fact]
    public async Task CustomerAdminAndOwnerPoliciesRequireRoleOrHomeTenantAllowlist()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddEntraWebAuth(Config());
        await using var provider = services.BuildServiceProvider();
        var auth = provider.GetRequiredService<IAuthorizationService>();
        var anotherTenant = Guid.NewGuid();

        Assert.True((await auth.AuthorizeAsync(User(anotherTenant, Guid.NewGuid(), new Claim("roles", "CustomerAdmin")),
            EntraWebAuth.CustomerAdmin)).Succeeded);
        Assert.False((await auth.AuthorizeAsync(User(anotherTenant, Guid.NewGuid()),
            EntraWebAuth.CustomerAdmin)).Succeeded);
        Assert.True((await auth.AuthorizeAsync(User(HomeTenant, OperatorId),
            EntraWebAuth.Owner)).Succeeded);
        Assert.True((await auth.AuthorizeAsync(User(HomeTenant, Guid.NewGuid(), new Claim("groups", OperatorGroup.ToString())),
            EntraWebAuth.Owner)).Succeeded);
        Assert.False((await auth.AuthorizeAsync(User(anotherTenant, OperatorId, new Claim("groups", OperatorGroup.ToString())),
            EntraWebAuth.Owner)).Succeeded);
        Assert.False((await auth.AuthorizeAsync(User(HomeTenant, Guid.NewGuid(),
            new Claim("roles", EntraWebAuth.Owner)), EntraWebAuth.Owner)).Succeeded);
        Assert.True((await auth.AuthorizeAsync(User(HomeTenant, Guid.NewGuid(),
            new Claim("roles", EntraWebAuth.Owner), new Claim("local_admin", "true"),
            new Claim("two_factor_enabled", "true")), EntraWebAuth.Owner)).Succeeded);
        Assert.False((await auth.AuthorizeAsync(User(HomeTenant, Guid.NewGuid(),
            new Claim("roles", EntraWebAuth.Owner), new Claim("local_admin", "true"),
            new Claim("two_factor_enabled", "true"), new Claim("must_change_password", "true")), EntraWebAuth.Owner)).Succeeded);
        Assert.False((await auth.AuthorizeAsync(User(HomeTenant, OperatorId,
            new Claim("roles", EntraWebAuth.Owner), new Claim("must_change_password", "true")), EntraWebAuth.Owner)).Succeeded);
        Assert.False((await auth.AuthorizeAsync(User(HomeTenant, OperatorId,
            new Claim("roles", EntraWebAuth.Owner), new Claim("local_admin", "true"),
            new Claim("two_factor_enabled", "false")), EntraWebAuth.Owner)).Succeeded);
        Assert.True((await auth.AuthorizeAsync(User(HomeTenant, OperatorId,
            new Claim("roles", EntraWebAuth.Owner), new Claim("local_admin", "true"),
            new Claim("two_factor_enabled", "true")), EntraWebAuth.Owner)).Succeeded);
        Assert.False((await auth.AuthorizeAsync(User(HomeTenant, OperatorId,
            new Claim("local_admin", "true"), new Claim("two_factor_enabled", "false")), "LocalAdminMfa")).Succeeded);
        Assert.True((await auth.AuthorizeAsync(User(HomeTenant, OperatorId,
            new Claim("local_admin", "true"), new Claim("two_factor_enabled", "true")), "LocalAdminMfa")).Succeeded);
    }

    [Fact]
    public async Task TenantRolesRequireAnEntraRoleAndAnExplicitTenantGrant()
    {
        var managedTenant = Guid.NewGuid();
        var scopedOperatorId = Guid.NewGuid();
        var scopedGroupId = Guid.NewGuid();
        var config = Config(new Dictionary<string, string?>
        {
            ["OperatorAuth:TenantGrants:0:ManagedTenantId"] = managedTenant.ToString(),
            ["OperatorAuth:TenantGrants:0:OperatorTenantId"] = HomeTenant.ToString(),
            ["OperatorAuth:TenantGrants:0:SubjectId"] = scopedOperatorId.ToString(),
            ["OperatorAuth:TenantGrants:0:Role"] = EntraWebAuth.TenantOperator,
            ["OperatorAuth:TenantGrants:1:ManagedTenantId"] = Guid.NewGuid().ToString(),
            ["OperatorAuth:TenantGrants:1:OperatorTenantId"] = HomeTenant.ToString(),
            ["OperatorAuth:TenantGrants:1:SubjectId"] = scopedGroupId.ToString(),
            ["OperatorAuth:TenantGrants:1:Role"] = EntraWebAuth.TenantApprover
        });
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddEntraWebAuth(config);
        await using var provider = services.BuildServiceProvider();
        var auth = provider.GetRequiredService<IAuthorizationService>();
        var grantOptions = provider.GetRequiredService<IOptions<OperatorAuthOptions>>().Value;
        var operatorUser = User(HomeTenant, scopedOperatorId, new Claim("roles", EntraWebAuth.TenantOperator));
        var viewerOnly = User(HomeTenant, scopedOperatorId, new Claim("roles", EntraWebAuth.TenantViewer));

        Assert.True((await auth.AuthorizeAsync(operatorUser, EntraWebAuth.TenantViewer)).Succeeded);
        Assert.True((await auth.AuthorizeAsync(operatorUser, EntraWebAuth.TenantOperator)).Succeeded);
        Assert.False((await auth.AuthorizeAsync(operatorUser, EntraWebAuth.TenantApprover)).Succeeded);
        Assert.True(EntraWebAuth.HasTenantGrant(grantOptions, operatorUser, managedTenant, EntraWebAuth.TenantOperator));
        Assert.False(EntraWebAuth.HasTenantGrant(grantOptions, operatorUser, Guid.NewGuid(), EntraWebAuth.TenantOperator));
        Assert.False((await auth.AuthorizeAsync(viewerOnly, EntraWebAuth.TenantOperator)).Succeeded);
        Assert.Empty(EntraWebAuth.GetManagedTenantIds(grantOptions,
            User(Guid.NewGuid(), scopedOperatorId, new Claim("roles", EntraWebAuth.TenantOperator))));
        var groupApprover = User(HomeTenant, Guid.NewGuid(), new Claim("groups", scopedGroupId.ToString()),
            new Claim("roles", EntraWebAuth.TenantApprover));
        Assert.True((await auth.AuthorizeAsync(groupApprover, EntraWebAuth.TenantApprover)).Succeeded);
    }

    [Fact]
    public void IdTokenIssuerMustMatchItsOrganizationalTenantClaim()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddEntraWebAuth(Config());
        using var provider = services.BuildServiceProvider();
        var validation = provider.GetRequiredService<IOptionsMonitor<OpenIdConnectOptions>>()
            .Get(OpenIdConnectDefaults.AuthenticationScheme).TokenValidationParameters;
        var validate = validation.IssuerValidator!;
        var token = new JsonWebToken("""{ "alg": "none" }""", JsonSerializer.Serialize(new { tid = HomeTenant }));
        var issuer = $"{EntraCredentials.LoginOrigin}/{HomeTenant:D}/v2.0";

        Assert.Equal(issuer, validate(issuer, token, validation));
        Assert.Throws<SecurityTokenInvalidIssuerException>(() =>
            validate($"{EntraCredentials.LoginOrigin}/{Guid.NewGuid():D}/v2.0", token, validation));
        Assert.Throws<SecurityTokenInvalidIssuerException>(() =>
            validate($"https://example.test/{HomeTenant:D}/v2.0", token, validation));
    }

    [EphemeralCertificateFact]
    public void CertificateAssertionUsesPs256AndSelectsTheConfiguredCertificate()
    {
        using var primary = new CertificateFiles();
        using var secondary = new CertificateFiles();
        using var credentials = new EntraCredentials(Config(new()
        {
            ["Entra:ActiveCertificateSlot"] = "Secondary",
            ["Entra:PrimaryCertificatePath"] = primary.Pfx,
            ["Entra:PrimaryPasswordPath"] = primary.Pass,
            ["Entra:SecondaryCertificatePath"] = secondary.Pfx,
            ["Entra:SecondaryPasswordPath"] = secondary.Pass
        }));
        var audience = EntraCredentials.TokenEndpoint(HomeTenant.ToString());
        var parts = credentials.CreateAssertion(audience).Split('.');
        using var header = JsonDocument.Parse(Base64Url.DecodeFromChars(parts[0]));
        using var claims = JsonDocument.Parse(Base64Url.DecodeFromChars(parts[1]));
        using var key = secondary.Certificate.GetRSAPublicKey()!;

        Assert.Equal("PS256", header.RootElement.GetProperty("alg").GetString());
        Assert.Equal(Base64Url.EncodeToString(SHA256.HashData(secondary.Certificate.RawData)),
            header.RootElement.GetProperty("x5t#S256").GetString());
        Assert.Equal(audience, claims.RootElement.GetProperty("aud").GetString());
        Assert.Equal(credentials.ClientId, claims.RootElement.GetProperty("iss").GetString());
        Assert.Equal(credentials.ClientId, claims.RootElement.GetProperty("sub").GetString());
        Assert.True(key.VerifyData(Encoding.ASCII.GetBytes($"{parts[0]}.{parts[1]}"),
            Base64Url.DecodeFromChars(parts[2]), HashAlgorithmName.SHA256, RSASignaturePadding.Pss));
    }

    [EphemeralCertificateFact]
    public async Task AppTokensValidateAudienceAndPreserveRetryAfter()
    {
        using var cert = new CertificateFiles();
        var services = new ServiceCollection();
        services.AddEntraTokens(Config(new()
        {
            ["Entra:PrimaryCertificatePath"] = cert.Pfx,
            ["Entra:PrimaryPasswordPath"] = cert.Pass
        }));
        services.AddHttpClient("Entra.TokenEndpoint").ConfigurePrimaryHttpMessageHandler(() => new ThrottledTokenEndpoint());
        await using var provider = services.BuildServiceProvider();
        var tokens = provider.GetRequiredService<IEntraTokens>();

        await Assert.ThrowsAsync<ArgumentException>(() =>
            tokens.GetAsync(HomeTenant, "https://contoso.sharepoint.com.example.test", CancellationToken.None));
        var exception = await Assert.ThrowsAsync<WorkloadHttpException>(() =>
            tokens.GetAsync(HomeTenant, "https://contoso.sharepoint.com", CancellationToken.None));
        Assert.Equal(HttpStatusCode.TooManyRequests, exception.StatusCode);
        Assert.Equal(TimeSpan.FromSeconds(60), exception.RetryAfter);
    }

    [EphemeralCertificateFact]
    public async Task RotationSwitchesAssertionAndTokenCacheWithoutRestartingAndKeepsLastValidKeyOnFailure()
    {
        using var primary = new CertificateFiles();
        using var secondary = new CertificateFiles();
        var marker = Path.Combine(Path.GetDirectoryName(primary.Pfx)!, "active-slot");
        File.WriteAllText(marker, "Primary");
        var endpoint = new RecordingTokenEndpoint();
        var services = new ServiceCollection();
        services.AddEntraTokens(Config(new()
        {
            ["Entra:ActiveCertificateSlotFile"] = marker,
            ["Entra:PrimaryCertificatePath"] = primary.Pfx,
            ["Entra:PrimaryPasswordPath"] = primary.Pass,
            ["Entra:SecondaryCertificatePath"] = secondary.Pfx,
            ["Entra:SecondaryPasswordPath"] = secondary.Pass
        }));
        services.AddHttpClient("Entra.TokenEndpoint").ConfigurePrimaryHttpMessageHandler(() => endpoint);
        await using var provider = services.BuildServiceProvider();
        var tokens = provider.GetRequiredService<IEntraTokens>();
        var credentials = provider.GetRequiredService<EntraCredentials>();
        var audience = EntraCredentials.TokenEndpoint(HomeTenant.ToString());
        var first = KeyId(primary.Certificate);
        var second = KeyId(secondary.Certificate);
        Task<string> GetAsync() => tokens.GetAsync(HomeTenant, EntraCredentials.GraphOrigin, CancellationToken.None);

        Assert.Equal(first, await GetAsync());
        Assert.Equal(first, await GetAsync());
        Assert.Equal(1, endpoint.Requests);

        File.Move(secondary.Pass, secondary.Pass + ".staged");
        ReplaceMarker("Secondary");
        Assert.Equal(first, await GetAsync());
        Assert.Equal(first, ReadKeyId(credentials.CreateAssertion(audience)));
        Assert.Equal(1, endpoint.Requests);

        File.Move(secondary.Pass + ".staged", secondary.Pass);
        Assert.Equal(second, await GetAsync());
        Assert.Equal(second, ReadKeyId(credentials.CreateAssertion(audience)));
        Assert.Equal(2, endpoint.Requests);

        ReplaceMarker("Invalid");
        Assert.Equal(second, await GetAsync());
        ReplaceMarker("Primary");
        Assert.Equal(first, await GetAsync());
        Assert.Equal(first, ReadKeyId(credentials.CreateAssertion(audience)));

        void ReplaceMarker(string value)
        {
            File.WriteAllText(marker + ".next", value + "\n");
            File.Move(marker + ".next", marker, overwrite: true);
        }
    }

    private static string KeyId(X509Certificate2 cert) =>
        Base64Url.EncodeToString(SHA256.HashData(cert.RawData));

    private static string ReadKeyId(string assertion)
    {
        using var header = JsonDocument.Parse(Base64Url.DecodeFromChars(assertion.Split('.')[0]));
        return header.RootElement.GetProperty("x5t#S256").GetString()!;
    }

    private sealed class RecordingTokenEndpoint : HttpMessageHandler
    {
        public int Requests { get; private set; }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            Requests++;
            var form = await request.Content!.ReadAsStringAsync(ct);
            var field = form.Split('&').Single(part => part.StartsWith("client_assertion=", StringComparison.Ordinal));
            var keyId = ReadKeyId(Uri.UnescapeDataString(field["client_assertion=".Length..]));
            return new(HttpStatusCode.OK)
            {
                Content = System.Net.Http.Json.JsonContent.Create(new
                {
                    token_type = "Bearer",
                    scope = "https://graph.microsoft.com/.default",
                    access_token = keyId,
                    expires_in = 3600,
                    ext_expires_in = 3600
                })
            };
        }
    }

    private static ClaimsPrincipal User(Guid tenant, Guid oid, params Claim[] claims) =>
        new(new ClaimsIdentity([new("tid", tenant.ToString()), new("oid", oid.ToString()), .. claims],
            "test", "name", "roles"));

    private static IConfiguration Config(Dictionary<string, string?>? more = null) =>
        new ConfigurationBuilder().AddInMemoryCollection(new Dictionary<string, string?>
        {
            ["Entra:ClientId"] = "4375bf6d-76ab-4acc-a911-589928d06877",
            ["Entra:PublicOrigin"] = "https://control.example.test",
            ["OperatorAuth:HomeTenantId"] = HomeTenant.ToString(),
            ["OperatorAuth:AllowedObjectIds:0"] = OperatorId.ToString(),
            ["OperatorAuth:AllowedGroupIds:0"] = OperatorGroup.ToString()
        }).AddInMemoryCollection(more).Build();

    private sealed class ThrottledTokenEndpoint : HttpMessageHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            Assert.Equal(EntraCredentials.TokenEndpoint(HomeTenant.ToString()), request.RequestUri!.AbsoluteUri);
            var form = await request.Content!.ReadAsStringAsync(ct);
            Assert.Contains("scope=https%3A%2F%2Fcontoso.sharepoint.com%2F.default", form);
            Assert.Contains("client_assertion=", form);
            Assert.DoesNotContain("client_secret=", form);
            return new(HttpStatusCode.TooManyRequests)
            {
                Headers = { RetryAfter = new RetryConditionHeaderValue(TimeSpan.FromSeconds(60)) }
            };
        }
    }

    private sealed class CertificateFiles : IDisposable
    {
        private readonly DirectoryInfo directory = Directory.CreateTempSubdirectory("m365-auth-test-");
        public X509Certificate2 Certificate { get; }
        public string Pfx => Path.Combine(directory.FullName, "key.pfx");
        public string Pass => Path.Combine(directory.FullName, "pass");

        public CertificateFiles()
        {
            using var rsa = RSA.Create(2048);
            var request = new CertificateRequest("CN=M365 Test", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
            var now = DateTimeOffset.UtcNow;
            Certificate = request.CreateSelfSigned(now.AddMinutes(-1), now.AddHours(1));
            var password = Guid.NewGuid().ToString("N");
            File.WriteAllText(Pass, password + "\n");
            File.WriteAllBytes(Pfx, Certificate.Export(X509ContentType.Pkcs12, password));
        }

        public void Dispose()
        {
            Certificate.Dispose();
            directory.Delete(recursive: true);
        }
    }
}

public sealed class EphemeralCertificateFactAttribute : FactAttribute
{
    public EphemeralCertificateFactAttribute()
    {
        if (OperatingSystem.IsMacOS())
            Skip = "macOS cannot import PKCS#12 into the ephemeral key store.";
    }
}
