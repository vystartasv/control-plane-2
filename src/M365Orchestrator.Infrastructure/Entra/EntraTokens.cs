using System.Net.Http.Json;
using System.Net;
using System.Text.Json;
using System.Text.Json.Serialization;
using M365Orchestrator.Domain;
using Microsoft.Extensions.Caching.Memory;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;

namespace M365Orchestrator.Infrastructure.Entra;

public static class EntraRegistration
{
    public static IServiceCollection AddEntraTokens(this IServiceCollection services, IConfiguration configuration)
    {
        services.TryAddSingleton(provider => new EntraCredentials(configuration,
            provider.GetService<Microsoft.Extensions.Logging.ILogger<EntraCredentials>>()));
        services.TryAddSingleton<IEntraTokens, EntraTokens>();
        services.AddMemoryCache();
        services.AddHttpClient(EntraTokens.ClientName, client => client.Timeout = TimeSpan.FromSeconds(30))
            .ConfigurePrimaryHttpMessageHandler(() => new HttpClientHandler { AllowAutoRedirect = false });
        return services;
    }
}

internal sealed class EntraTokens(
    IHttpClientFactory clients, IMemoryCache cache, EntraCredentials credentials) : IEntraTokens
{
    internal const string ClientName = "Entra.TokenEndpoint";

    public async Task<string> GetAsync(Guid tenantId, string resource, CancellationToken ct)
        => await GetAsync(tenantId, resource, null, ct);

    public async Task<string> GetForSlotAsync(Guid tenantId, string resource, string slot, CancellationToken ct)
        => await GetAsync(tenantId, resource, slot, ct);

    private async Task<string> GetAsync(Guid tenantId, string resource, string? slot, CancellationToken ct)
    {
        if (tenantId == Guid.Empty)
            throw new ArgumentException("An Entra tenant ID is required.", nameof(tenantId));
        if (!Uri.TryCreate(resource, UriKind.Absolute, out var uri) ||
            uri.Scheme != Uri.UriSchemeHttps || !uri.IsDefaultPort || uri.UserInfo.Length != 0 ||
            uri.PathAndQuery != "/" || uri.Fragment.Length != 0 ||
            (uri.Host != "graph.microsoft.com" && !uri.Host.EndsWith(".sharepoint.com", StringComparison.Ordinal)))
            throw new ArgumentException("The resource must be a Microsoft Graph or SharePoint Online HTTPS origin.", nameof(resource));

        var origin = uri.GetLeftPart(UriPartial.Authority);
        var keyId = slot is null ? credentials.KeyId : credentials.KeyIdForSlot(slot);
        if (cache.TryGetValue((typeof(EntraTokens), credentials.ClientId, tenantId, origin, keyId), out string? cached))
            return cached!;

        var endpoint = EntraCredentials.TokenEndpoint(tenantId.ToString());
        var (_, assertion) = slot is null ? credentials.Sign(endpoint) : credentials.Sign(endpoint, slot);
        using var data = new FormUrlEncodedContent(new Dictionary<string, string>
        {
            ["client_id"] = credentials.ClientId,
            ["scope"] = $"{origin}/.default",
            ["grant_type"] = "client_credentials",
            ["client_assertion_type"] = EntraCredentials.AssertionType,
            ["client_assertion"] = assertion
        });
        using var client = clients.CreateClient(ClientName);
        using var response = await client.PostAsync(endpoint, data, ct);
        if (!response.IsSuccessStatusCode)
        {
            if (await IsAuthorizationFailureAsync(response, ct))
                throw new TenantAuthorizationException();
            throw new WorkloadHttpException("Entra app-only token acquisition failed.", response.StatusCode,
                response.Headers.RetryAfter?.Delta ?? response.Headers.RetryAfter?.Date - DateTimeOffset.UtcNow);
        }
        var token = await response.Content.ReadFromJsonAsync<TokenResponse>(cancellationToken: ct);
        if (token is null || string.IsNullOrWhiteSpace(token.AccessToken) || token.ExpiresIn <= 0)
            throw new InvalidOperationException("Entra returned an invalid app-only token response.");

        return cache.Set((typeof(EntraTokens), credentials.ClientId, tenantId, origin, keyId), token.AccessToken,
            TimeSpan.FromSeconds(Math.Max(1, token.ExpiresIn - 120)));
    }

    private sealed record TokenResponse(
        [property: JsonPropertyName("access_token")] string AccessToken,
        [property: JsonPropertyName("expires_in")] int ExpiresIn);

    private static async Task<bool> IsAuthorizationFailureAsync(HttpResponseMessage response, CancellationToken ct)
    {
        if (response.StatusCode is HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden)
            return true;
        if (response.StatusCode != HttpStatusCode.BadRequest) return false;
        try
        {
            using var body = await JsonDocument.ParseAsync(await response.Content.ReadAsStreamAsync(ct), cancellationToken: ct);
            var root = body.RootElement;
            var code = root.TryGetProperty("error", out var error) && error.ValueKind == JsonValueKind.String ? error.GetString() : null;
            var description = root.TryGetProperty("error_description", out var detail) && detail.ValueKind == JsonValueKind.String
                ? detail.GetString() : null;
            return code is "invalid_client" or "invalid_grant" or "unauthorized_client"
                || description?.Contains("AADSTS65001", StringComparison.OrdinalIgnoreCase) == true
                || description?.Contains("AADSTS700016", StringComparison.OrdinalIgnoreCase) == true
                || description?.Contains("AADSTS7000215", StringComparison.OrdinalIgnoreCase) == true;
        }
        catch (JsonException) { return false; }
    }
}
