using System.Net;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;
using Microsoft.Identity.Client;
using M365Orchestrator.Domain;

namespace M365Orchestrator.Infrastructure.Entra;

public static class EntraRegistration
{
    public static IServiceCollection AddEntraTokens(this IServiceCollection services, IConfiguration configuration)
    {
        services.TryAddSingleton(provider => new EntraCredentials(configuration,
            provider.GetService<Microsoft.Extensions.Logging.ILogger<EntraCredentials>>()));
        services.TryAddSingleton<IEntraTokens, EntraTokens>();
        services.AddHttpClient(EntraTokens.ClientName, client => client.Timeout = TimeSpan.FromSeconds(30))
            .ConfigurePrimaryHttpMessageHandler(() => new HttpClientHandler { AllowAutoRedirect = false });
        return services;
    }
}

internal sealed class EntraTokens(IHttpClientFactory clients, EntraCredentials credentials) : IEntraTokens, IDisposable
{
    internal const string ClientName = "Entra.TokenEndpoint";
    private readonly object sync = new();
    private readonly Dictionary<(string ClientId, string KeyId), IConfidentialClientApplication> applications = [];
    private readonly List<System.Security.Cryptography.X509Certificates.X509Certificate2> certificates = [];

    public Task<string> GetAsync(Guid tenantId, string resource, CancellationToken ct) =>
        GetAsync(tenantId, resource, null, ct);

    public Task<string> GetForSlotAsync(Guid tenantId, string resource, string slot, CancellationToken ct) =>
        GetAsync(tenantId, resource, slot, ct);

    private async Task<string> GetAsync(Guid tenantId, string resource, string? requestedSlot, CancellationToken ct)
    {
        if (tenantId == Guid.Empty)
            throw new ArgumentException("An Entra tenant ID is required.", nameof(tenantId));
        if (!Uri.TryCreate(resource, UriKind.Absolute, out var uri) ||
            uri.Scheme != Uri.UriSchemeHttps || !uri.IsDefaultPort || uri.UserInfo.Length != 0 ||
            uri.PathAndQuery != "/" || uri.Fragment.Length != 0 ||
            (uri.Host != "graph.microsoft.com" && !uri.Host.EndsWith(".sharepoint.com", StringComparison.Ordinal)))
            throw new ArgumentException("The resource must be a Microsoft Graph or SharePoint Online HTTPS origin.", nameof(resource));

        var slot = requestedSlot ?? credentials.ActiveSlot;
        var (certificate, keyId) = credentials.LoadCertificateForSlot(slot);
        var clientId = credentials.ClientId;
        IConfidentialClientApplication application;
        lock (sync)
        {
            var key = (clientId, keyId);
            if (applications.TryGetValue(key, out application!))
                certificate.Dispose();
            else
            {
                application = ConfidentialClientApplicationBuilder.Create(clientId)
                    .WithAuthority(AzureCloudInstance.AzurePublic, AadAuthorityAudience.AzureAdMultipleOrgs)
                    .WithCertificate(certificate)
                    .WithHttpClientFactory(new MsalHttpClientFactory(clients))
                    .Build();
                applications.Add(key, application);
                certificates.Add(certificate);
            }
        }

        try
        {
            return (await application.AcquireTokenForClient([$"{uri.GetLeftPart(UriPartial.Authority)}/.default"])
                .WithTenantId(tenantId.ToString("D")).ExecuteAsync(ct)).AccessToken;
        }
        catch (MsalServiceException ex)
        {
            if (ex.StatusCode is 401 or 403 || ex.ErrorCode is "invalid_client" or "invalid_grant" or "unauthorized_client"
                || ex.ResponseBody?.Contains("AADSTS65001", StringComparison.OrdinalIgnoreCase) == true
                || ex.ResponseBody?.Contains("AADSTS700016", StringComparison.OrdinalIgnoreCase) == true
                || ex.ResponseBody?.Contains("AADSTS7000215", StringComparison.OrdinalIgnoreCase) == true)
                throw new TenantAuthorizationException();

            throw new WorkloadHttpException("Entra app-only token acquisition failed.", (HttpStatusCode)ex.StatusCode,
                GetRetryAfter(ex), ex.CorrelationId.ToString());
        }
        catch (MsalClientException ex)
        {
            throw new HttpRequestException("Entra app-only token acquisition failed.", ex);
        }
    }

    private static TimeSpan? GetRetryAfter(MsalServiceException exception)
    {
        return exception.Headers.RetryAfter?.Delta
            ?? (exception.Headers.RetryAfter?.Date is { } date ? date - DateTimeOffset.UtcNow : null);
    }

    public void Dispose()
    {
        lock (sync)
        {
            foreach (var certificate in certificates) certificate.Dispose();
            certificates.Clear();
            applications.Clear();
        }
    }

    private sealed class MsalHttpClientFactory(IHttpClientFactory clients) : IMsalHttpClientFactory
    {
        public HttpClient GetHttpClient() => clients.CreateClient(ClientName);
    }
}
