using System.Security.Cryptography;
using System.Text;
using Microsoft.AspNetCore.WebUtilities;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Infrastructure.Entra;

namespace M365Orchestrator.Web.Auth;

public static partial class EntraWebAuth
{
    public static IEndpointRouteBuilder MapEntraAuth(this IEndpointRouteBuilder endpoints)
    {
        endpoints.MapGet("/auth/signin", () => Results.Challenge(
            new AuthenticationProperties { RedirectUri = "/admin" },
            [OpenIdConnectDefaults.AuthenticationScheme]));
        endpoints.MapGet("/auth/consent/start", StartConsentAsync).RequireAuthorization(CustomerAdmin);
        endpoints.MapGet(ConsentCallback, CompleteConsentAsync).RequireAuthorization(CustomerAdmin);
        return endpoints;
    }

    private static async Task<IResult> StartConsentAsync(HttpContext http, IConfiguration configuration,
        OrchestratorDb db, EntraCredentials credentials, CancellationToken ct)
    {
        SecureConsentResponse(http);
        var tenant = GetTenantId(http.User)!.Value;
        var oid = ClaimId(http.User, "oid")!.Value;
        var state = WebEncoders.Base64UrlEncode(RandomNumberGenerator.GetBytes(32));
        var nonce = ConsentKey(tenant, oid, state);
        await db.Database.ExecuteSqlInterpolatedAsync($"""
            WITH expired AS (DELETE FROM consent_nonces WHERE expires_at <= now())
            INSERT INTO consent_nonces (nonce, expires_at)
            VALUES ({nonce}, now() + interval '10 minutes')
            """, ct);

        var redirect = QueryHelpers.AddQueryString(
            $"{EntraCredentials.LoginOrigin}/{tenant:D}/v2.0/adminconsent",
            new Dictionary<string, string?>
            {
                ["client_id"] = credentials.ClientId,
                ["redirect_uri"] = PublicOrigin(configuration) + ConsentCallback,
                ["scope"] = EntraCredentials.GraphOrigin + "/.default",
                ["state"] = state
            });
        return Results.Redirect(redirect);
    }

    private static async Task<IResult> CompleteConsentAsync(HttpContext http, OrchestratorDb db,
        OrchestratorStore store, CancellationToken ct)
    {
        SecureConsentResponse(http);
        var query = http.Request.Query;
        var tenant = GetTenantId(http.User)!.Value;
        var oid = ClaimId(http.User, "oid")!.Value;
        if (query["state"].Count != 1 || query["state"][0] is not { Length: 43 } state)
            return Results.BadRequest("Invalid or expired consent request.");

        await using var tx = await db.Database.BeginTransactionAsync(ct);
        var nonce = ConsentKey(tenant, oid, state);
        var consumed = await db.Database.ExecuteSqlInterpolatedAsync($"""
            DELETE FROM consent_nonces WHERE nonce = {nonce} AND expires_at > now()
            """, ct);
        if (consumed != 1)
            return Results.BadRequest("Invalid or expired consent request.");

        // Entra's callback tenant is untrusted. The cookie and nonce identify the enrolling tenant.
        IResult result;
        if (query.ContainsKey("error") || query["admin_consent"].Count != 1 ||
            !string.Equals(query["admin_consent"][0], "true", StringComparison.OrdinalIgnoreCase))
            result = Results.BadRequest("Microsoft Entra admin consent was declined or incomplete.");
        else if (query["tenant"].Count != 1 ||
            !Guid.TryParseExact(query["tenant"][0], "D", out var callbackTenant) || callbackTenant != tenant)
            result = Results.BadRequest("Consent must be granted in the signed-in tenant.");
        else
        {
            await store.EnrollTenantAsync(tenant, ct, oid);
            result = Results.LocalRedirect("/onboarding");
        }

        await tx.CommitAsync(ct);
        return result;
    }

    private static string ConsentKey(Guid tenant, Guid oid, string state) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes($"{tenant:N}:{oid:N}:{state}")));

    private static void SecureConsentResponse(HttpContext http)
    {
        http.Response.Headers.CacheControl = "no-store";
        http.Response.Headers["Referrer-Policy"] = "no-referrer";
    }
}
