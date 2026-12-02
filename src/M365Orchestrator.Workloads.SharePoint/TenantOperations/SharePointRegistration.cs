using System.Net;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using M365Orchestrator.Domain;

namespace M365Orchestrator.Workloads.SharePoint.TenantOperations;

public static class SharePointRegistration
{
    public static IServiceCollection AddSharePointWorkloads(this IServiceCollection services, IConfiguration configuration)
    {
        services.AddPnPCore(options => options.DisableTelemetry = true,
            client => client.ConfigurePrimaryHttpMessageHandler(CreateHandler),
            client => client.ConfigurePrimaryHttpMessageHandler(CreateHandler));
        services.AddScoped<SharePointContexts>();
        services.AddScoped<IM365WorkloadProvider, SharePointWorkloadProvider>();
        services.AddScoped<WorkloadRegistry>();

        services.AddSingleton(_ => new SppkgStore(configuration["Packages:RootPath"] ?? "/data/sppkg_store",
            configuration.GetSection("Packages:AllowedGraphScopes").GetChildren()
                .Select(scope => scope.Value?.Trim()).OfType<string>()));

        services.AddHttpClient("SharePoint.TenantDiscovery", client => client.Timeout = TimeSpan.FromSeconds(30))
            .ConfigurePrimaryHttpMessageHandler(CreateHandler)
            .AddTypedClient((client, provider) => new SharePointTenantOperations(client,
                provider.GetRequiredService<IEntraTokens>(), provider.GetRequiredService<SppkgStore>(),
                Guid.TryParse(configuration["Entra:ClientId"], out var clientId) && clientId != Guid.Empty
                    ? clientId
                    : throw new InvalidOperationException("Entra:ClientId must be the application's GUID."),
                provider.GetRequiredService<SharePointContexts>()));
        return services;
    }

    private static HttpClientHandler CreateHandler() =>
        new() { AllowAutoRedirect = false, UseCookies = false, AutomaticDecompression = DecompressionMethods.All };
}
