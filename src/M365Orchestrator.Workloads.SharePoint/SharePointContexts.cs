using System.Net.Http.Headers;
using M365Orchestrator.Domain;
using PnP.Core.Services;

namespace M365Orchestrator.Workloads.SharePoint;

public sealed class SharePointContexts(IPnPContextFactory factory, IEntraTokens tokens)
{
    public async Task<PnPContext> OpenAsync(TenantContext tenant, Uri site, CancellationToken ct)
    {
        var root = Origin(Parse(tenant.SpoRootUrl));
        var admin = Origin(Parse(tenant.SpoAdminUrl));
        var origin = Origin(Parse(site.OriginalString));
        if (origin != root && origin != admin)
            throw new ArgumentException("SharePoint URL is outside the connected tenant.", nameof(site));

        var context = await factory.CreateAsync(site, new TenantAuthentication(tokens, tenant.EntraTenantId, root, admin, ct), ct);
        context.GraphFirst = false;
        return context;
    }

    public static Uri TenantSite(TenantContext tenant, string value)
    {
        var site = Parse(value);
        return ManifestIdentity.SharePointSite(site.AbsoluteUri, Parse(tenant.SpoRootUrl).AbsoluteUri);
    }

    internal static Uri Parse(string value)
    {
        if (!Uri.TryCreate(value, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps ||
            !uri.IsDefaultPort || uri.UserInfo.Length != 0 || uri.Query.Length != 0 || uri.Fragment.Length != 0 ||
            value.Contains('\\') || uri.AbsolutePath.Contains('%') ||
            !uri.DnsSafeHost.EndsWith(".sharepoint.com", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("A valid SharePoint Online HTTPS URL is required.");
        return uri;
    }

    private static string Origin(Uri uri) => uri.GetLeftPart(UriPartial.Authority);

    private sealed class TenantAuthentication(IEntraTokens tokens, Guid tenantId, string root, string admin,
        CancellationToken ct) : IAuthenticationProvider
    {
        public async Task AuthenticateRequestAsync(Uri resource, HttpRequestMessage request)
        {
            var requestOrigin = Origin(request.RequestUri ?? throw new InvalidOperationException("Missing request URI."));
            if (Origin(resource) != requestOrigin)
                throw new InvalidOperationException("Token audience does not match the request origin.");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", await GetAccessTokenAsync(resource));
        }

        public Task<string> GetAccessTokenAsync(Uri resource, string[] scopes) => GetAccessTokenAsync(resource);

        public Task<string> GetAccessTokenAsync(Uri resource)
        {
            var audience = Origin(resource);
            if (audience != root && audience != admin && audience != "https://graph.microsoft.com")
                throw new InvalidOperationException("Unrecognized Microsoft 365 token audience.");
            return tokens.GetAsync(tenantId, audience, ct);
        }
    }
}
