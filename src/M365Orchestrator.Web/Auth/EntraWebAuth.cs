using System.IdentityModel.Tokens.Jwt;
using System.Security.Claims;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.AspNetCore.Identity;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Domain;
using Microsoft.IdentityModel.JsonWebTokens;
using Microsoft.IdentityModel.Tokens;
using Microsoft.IdentityModel.Validators;
using M365Orchestrator.Infrastructure.Entra;
using M365Orchestrator.Infrastructure;

namespace M365Orchestrator.Web.Auth;

public static partial class EntraWebAuth
{
    public const string CustomerAdmin = "CustomerAdmin";
    public const string Owner = "Owner";
    public const string TenantViewer = "TenantViewer";
    public const string TenantOperator = "TenantOperator";
    public const string TenantApprover = "TenantApprover";
    private const string Organizations = EntraCredentials.LoginOrigin + "/organizations/v2.0";
    private const string ConsentCallback = "/auth/consent/callback";
    private const string GlobalAdministrator = "62e90394-69f5-4237-9190-012177145e10";
    private const string SharePointAdministrator = "f28a1f50-f6e7-4571-818b-6a12f2af6b6c";
    private static readonly Guid ConsumerTenant = Guid.Parse("9188040d-6c67-4c5b-b112-36a304b66dad");
    internal const string MfaPendingScheme = "MfaPending";

    public static IServiceCollection AddEntraWebAuth(this IServiceCollection services, IConfiguration configuration)
    {
        var homeTenant = Guid.TryParse(configuration["OperatorAuth:HomeTenantId"], out var configuredHome)
            ? configuredHome : Guid.Empty;
        var users = ReadAllowlist(configuration, "OperatorAuth:AllowedObjectIds");
        var groups = ReadAllowlist(configuration, "OperatorAuth:AllowedGroupIds");
        var operatorAuth = configuration.GetSection("OperatorAuth").Get<OperatorAuthOptions>() ?? new();
        services.AddOptions<OperatorAuthOptions>().Bind(configuration.GetSection("OperatorAuth"));
        services.AddEntraTokens(configuration);
        services.AddIdentity<LocalAdmin, IdentityRole<Guid>>(options =>
            {
                options.User.RequireUniqueEmail = true;
                options.Password.RequiredLength = 14;
                options.Password.RequireDigit = false;
                options.Password.RequireLowercase = false;
                options.Password.RequireUppercase = false;
                options.Password.RequireNonAlphanumeric = false;
                options.Lockout.AllowedForNewUsers = true;
                options.Lockout.MaxFailedAccessAttempts = 5;
                options.Lockout.DefaultLockoutTimeSpan = TimeSpan.FromMinutes(15);
            })
            .AddEntityFrameworkStores<OrchestratorDb>()
            .AddDefaultTokenProviders();
        services.AddScoped<IUserClaimsPrincipalFactory<LocalAdmin>, LocalAdminClaimsPrincipalFactory>();
        services.ConfigureApplicationCookie(options =>
        {
            options.Cookie.Name = "m365-session";
            options.Cookie.Path = "/";
            options.Cookie.SecurePolicy = CookieSecurePolicy.SameAsRequest;
            options.Cookie.HttpOnly = true;
            options.Cookie.SameSite = SameSiteMode.Lax;
            options.LoginPath = "/setup";
            options.ExpireTimeSpan = TimeSpan.FromHours(1);
            options.SlidingExpiration = false;
            options.Events.OnRedirectToAccessDenied = context =>
            {
                context.Response.StatusCode = StatusCodes.Status403Forbidden;
                return Task.CompletedTask;
            };
            options.Events.OnValidatePrincipal = context =>
            {
                if (context.Principal?.HasClaim("local_admin", "true") == true)
                    return SecurityStampValidator.ValidatePrincipalAsync(context);
                return Task.CompletedTask;
            };
        });
        services.AddAuthentication().AddCookie(MfaPendingScheme, options =>
        {
            options.Cookie.Name = "m365-mfa-pending";
            options.Cookie.Path = "/";
            options.Cookie.HttpOnly = true;
            options.Cookie.SecurePolicy = CookieSecurePolicy.SameAsRequest;
            options.Cookie.SameSite = SameSiteMode.Strict;
            options.ExpireTimeSpan = TimeSpan.FromMinutes(10);
            options.SlidingExpiration = false;
            options.Events.OnRedirectToLogin = context =>
            {
                context.Response.StatusCode = StatusCodes.Status401Unauthorized;
                return Task.CompletedTask;
            };
        });
        services.AddAuthentication()
            .AddOpenIdConnect(options =>
            {
                options.SignInScheme = IdentityConstants.ApplicationScheme;
                options.Authority = Organizations;
                options.ClientId = Guid.TryParse(configuration["Entra:ClientId"], out var configuredClient)
                    && configuredClient != Guid.Empty ? configuredClient.ToString("D") : "unconfigured";
                options.CallbackPath = "/signin-oidc";
                options.ResponseType = "code";
                options.UsePkce = true;
                options.MapInboundClaims = false;
                options.Scope.Clear();
                options.Scope.Add("openid");
                options.Scope.Add("profile");
                options.TokenValidationParameters.NameClaimType = "name";
                options.TokenValidationParameters.RoleClaimType = "roles";
                options.TokenValidationParameters.IssuerValidator = ValidateIssuer;
                options.TokenValidationParameters.EnableAadSigningKeyIssuerValidation();
                options.Events.OnRedirectToIdentityProvider = context =>
                {
                    if (!Guid.TryParse(configuration["Entra:ClientId"], out var clientId) || clientId == Guid.Empty)
                    {
                        context.Response.Redirect("/setup");
                        context.HandleResponse();
                    }
                    else if ((context.Request.Path.StartsWithSegments("/api")
                        && !context.Properties.Items.ContainsKey("link_local_admin_id")) || context.Request.Path == ConsentCallback)
                    {
                        context.Response.StatusCode = StatusCodes.Status401Unauthorized;
                        context.HandleResponse();
                    }
                    else
                    {
                        context.ProtocolMessage.ClientId = clientId.ToString("D");
                        context.ProtocolMessage.RedirectUri = PublicOrigin(configuration) + options.CallbackPath;
                    }
                    return Task.CompletedTask;
                };
                options.Events.OnAuthorizationCodeReceived = context =>
                {
                    var endpoint = EntraCredentials.TokenEndpoint("organizations");
                    var credentials = context.HttpContext.RequestServices.GetRequiredService<EntraCredentials>();
                    var request = context.TokenEndpointRequest!;
                    request.ClientId = credentials.ClientId;
                    request.TokenEndpoint = endpoint;
                    request.ClientAssertionType = EntraCredentials.AssertionType;
                    request.ClientAssertion = credentials.CreateAssertion(endpoint);
                    return Task.CompletedTask;
                };
                options.Events.OnTokenValidated = async context =>
                {
                    if (context.Principal is not { } principal ||
                        GetTenantId(principal) is null ||
                        ClaimId(principal, "oid") is null)
                    {
                        context.Fail("Organizational tenant and user claims are required.");
                        return;
                    }
                    var db = context.HttpContext.RequestServices.GetRequiredService<OrchestratorDb>();
                    var principalFactory = context.HttpContext.RequestServices
                        .GetRequiredService<IUserClaimsPrincipalFactory<LocalAdmin>>();
                    var tenant = GetTenantId(principal)!.Value;
                    var oid = ClaimId(principal, "oid")!.Value;
                    var linkId = context.Properties?.Items is { } items
                        && items.TryGetValue("link_local_admin_id", out var value) ? value : null;
                    var admin = linkId is not null && Guid.TryParse(linkId, out var adminId)
                        ? await db.LocalAdmins.SingleOrDefaultAsync(a => a.Id == adminId && a.IsEnabled,
                            context.HttpContext.RequestAborted)
                        : await db.LocalAdmins.AsNoTracking().SingleOrDefaultAsync(a => a.IsEnabled
                            && a.LinkedEntraOid == oid && a.LinkedEntraTid == tenant,
                            context.HttpContext.RequestAborted);
                    if (admin is not null && (admin.LinkedEntraOid is null
                            || admin.LinkedEntraOid == oid && admin.LinkedEntraTid == tenant)
                        && principal.Identity is ClaimsIdentity identity)
                    {
                        if (linkId is not null)
                        {
                            admin.LinkedEntraOid = oid;
                            admin.LinkedEntraTid = tenant;
                            await db.SaveChangesAsync(context.HttpContext.RequestAborted);
                        }
                        var localPrincipal = await principalFactory.CreateAsync(admin);
                        var localIdentity = (ClaimsIdentity)localPrincipal.Identity!;
                        localIdentity.AddClaim(new Claim("local_operator", "true"));
                        foreach (var claim in principal.Claims.Where(claim => claim.Type is "tid" or "oid" or "wids" or "groups"
                                     || claim.Type == "roles" && claim.Value != Owner))
                        {
                            if (claim.Type == "roles")
                            {
                                if (localIdentity.RoleClaimType != "roles")
                                    localIdentity.AddClaim(new Claim(localIdentity.RoleClaimType, claim.Value));
                                localIdentity.AddClaim(claim);
                            }
                            else localIdentity.AddClaim(claim);
                        }
                        context.Principal = localPrincipal;
                    }
                    else if (linkId is not null)
                        context.Fail("This Entra account is already linked to another account.");
                };
                options.Events.OnTicketReceived = async context =>
                {
                    var id = context.Principal?.FindFirstValue("local_admin_id");
                    if (!Guid.TryParse(id, out var adminId)) return;
                    var pendingIdentity = new ClaimsIdentity(
                        [new Claim(ClaimTypes.NameIdentifier, adminId.ToString("D"))], MfaPendingScheme);
                    await context.HttpContext.SignOutAsync(IdentityConstants.ApplicationScheme);
                    await context.HttpContext.SignInAsync(MfaPendingScheme, new ClaimsPrincipal(pendingIdentity),
                        new AuthenticationProperties { IsPersistent = false, AllowRefresh = false });
                    context.HandleResponse();
                    context.HttpContext.Response.Redirect("/setup");
                };
                options.Events.OnRemoteFailure = async context =>
                {
                    context.HandleResponse();
                    context.Response.StatusCode = StatusCodes.Status400BadRequest;
                    await context.Response.WriteAsync("Microsoft Entra sign-in could not be completed.");
                };
            });
        bool IsOwner(ClaimsPrincipal user) =>
            !user.HasClaim("must_change_password", "true") &&
            (!user.HasClaim("local_admin", "true") || user.HasClaim("two_factor_enabled", "true")) &&
            (user.HasClaim("local_admin", "true") && user.IsInRole(Owner)
             || GetTenantId(user) == homeTenant && homeTenant != Guid.Empty && ClaimId(user, "oid") is { } oid &&
             (users.Contains(oid) || user.FindAll("groups")
                 .Any(group => Guid.TryParse(group.Value, out var id) && groups.Contains(id))));

        services.AddAuthorizationBuilder()
            .AddPolicy(CustomerAdmin, policy => policy.RequireAuthenticatedUser()
                .RequireAssertion(context => IsCustomerAdminPrincipal(context.User)))
            .AddPolicy(Owner, policy => policy.RequireAuthenticatedUser()
                .RequireAssertion(context => IsOwner(context.User)))
            .AddPolicy(TenantViewer, policy => policy.RequireAuthenticatedUser()
                .RequireAssertion(context => IsOwner(context.User) || HasAnyTenantGrant(operatorAuth, context.User,
                    TenantViewer, TenantOperator, TenantApprover)))
            .AddPolicy("TenantViewerOrCustomerAdmin", policy => policy.RequireAuthenticatedUser()
                .RequireAssertion(context => IsOwner(context.User) || IsCustomerAdminPrincipal(context.User)
                    || HasAnyTenantGrant(operatorAuth, context.User, TenantViewer, TenantOperator, TenantApprover)))
            .AddPolicy(TenantOperator, policy => policy.RequireAuthenticatedUser()
                .RequireAssertion(context => IsOwner(context.User) || HasAnyTenantGrant(operatorAuth, context.User,
                    TenantOperator)))
            .AddPolicy(TenantApprover, policy => policy.RequireAuthenticatedUser()
                .RequireAssertion(context => IsOwner(context.User) || HasAnyTenantGrant(operatorAuth, context.User,
                    TenantApprover)))
            .AddPolicy("LocalAdminMfa", policy => policy.RequireAuthenticatedUser()
                .RequireClaim("local_admin", "true")
                .RequireClaim("two_factor_enabled", "true"));
        return services;
    }

    public static Guid? GetTenantId(ClaimsPrincipal principal) =>
        ClaimId(principal, "tid") is { } tenant && tenant != ConsumerTenant ? tenant : null;

    public static bool IsCustomerAdminPrincipal(ClaimsPrincipal user) =>
        GetTenantId(user) is not null && ClaimId(user, "oid") is not null &&
        (user.IsInRole(CustomerAdmin) || user.FindAll("wids").Any(role =>
            role.Value is GlobalAdministrator or SharePointAdministrator));

    public static IReadOnlySet<Guid> GetManagedTenantIds(OperatorAuthOptions options, ClaimsPrincipal principal)
    {
        if (GetTenantId(principal) is not Guid operatorTenant) return new HashSet<Guid>();
        // Each grant is an explicit managed tenant + operator tenant + token subject + app-role binding.
        var subjectIds = principal.FindAll("groups").Select(claim => Guid.TryParse(claim.Value, out var id) ? id : Guid.Empty)
            .Append(ClaimId(principal, "oid") ?? Guid.Empty).Where(id => id != Guid.Empty).ToHashSet();
        var roles = principal.FindAll("roles").Concat(principal.FindAll(ClaimTypes.Role))
            .Select(claim => claim.Value).ToHashSet(StringComparer.Ordinal);
        return options.TenantGrants
            .Where(grant => grant.ManagedTenantId != Guid.Empty && grant.OperatorTenantId == operatorTenant
                && grant.SubjectId != Guid.Empty && subjectIds.Contains(grant.SubjectId)
                && roles.Contains(grant.Role) && grant.Role is TenantViewer or TenantOperator or TenantApprover)
            .Select(grant => grant.ManagedTenantId).ToHashSet();
    }

    public static bool HasTenantGrant(OperatorAuthOptions options, ClaimsPrincipal principal, Guid managedTenantId,
        params string[] allowedRoles)
    {
        if (GetTenantId(principal) is not Guid operatorTenant || managedTenantId == Guid.Empty) return false;
        var subjectIds = principal.FindAll("groups").Select(claim => Guid.TryParse(claim.Value, out var id) ? id : Guid.Empty)
            .Append(ClaimId(principal, "oid") ?? Guid.Empty).Where(id => id != Guid.Empty).ToHashSet();
        var roles = principal.FindAll("roles").Concat(principal.FindAll(ClaimTypes.Role))
            .Select(claim => claim.Value).ToHashSet(StringComparer.Ordinal);
        return options.TenantGrants.Any(grant => grant.ManagedTenantId == managedTenantId
            && grant.OperatorTenantId == operatorTenant && subjectIds.Contains(grant.SubjectId)
            && grant.Role is TenantViewer or TenantOperator or TenantApprover
            && allowedRoles.Contains(grant.Role, StringComparer.Ordinal) && roles.Contains(grant.Role));
    }

    private static bool HasAnyTenantGrant(OperatorAuthOptions options, ClaimsPrincipal principal,
        params string[] allowedRoles)
    {
        var managedIds = GetManagedTenantIds(options, principal);
        return managedIds.Any(managedTenant => HasTenantGrant(options, principal, managedTenant, allowedRoles));
    }

    private static string ValidateIssuer(string issuer, SecurityToken token, TokenValidationParameters _)
    {
        var tenant = token switch
        {
            JsonWebToken jwt when jwt.TryGetPayloadValue<string>("tid", out var tid) => tid,
            JwtSecurityToken jwt => jwt.Claims.FirstOrDefault(claim => claim.Type == "tid")?.Value,
            _ => null
        };
        if (!Guid.TryParseExact(tenant, "D", out var id) || id == Guid.Empty || id == ConsumerTenant ||
            issuer != $"{EntraCredentials.LoginOrigin}/{tenant}/v2.0")
            throw new SecurityTokenInvalidIssuerException("Entra issuer does not match the organizational tenant claim.");
        return issuer;
    }

    private static Guid? ClaimId(ClaimsPrincipal principal, string claim) =>
        Guid.TryParse(principal.FindFirstValue(claim), out var id) && id != Guid.Empty ? id : null;

    private static Guid RequireId(string? value, string key) =>
        Guid.TryParse(value, out var id) && id != Guid.Empty
            ? id
            : throw new InvalidOperationException($"{key} must be a nonempty GUID.");

    private static HashSet<Guid> ReadAllowlist(IConfiguration configuration, string key) => configuration.GetSection(key)
        .GetChildren().Where(entry => !string.IsNullOrWhiteSpace(entry.Value))
        .Select(entry => RequireId(entry.Value, entry.Path)).ToHashSet();

    private static string PublicOrigin(IConfiguration configuration)
    {
        if (!Uri.TryCreate(configuration["Entra:PublicOrigin"], UriKind.Absolute, out var origin) ||
            origin.Scheme != Uri.UriSchemeHttps && !(origin.Scheme == Uri.UriSchemeHttp && origin.IsLoopback) || origin.UserInfo.Length != 0 ||
            origin.PathAndQuery != "/" || origin.Fragment.Length != 0)
            throw new InvalidOperationException("Entra:PublicOrigin must be an HTTPS origin.");
        return origin.GetLeftPart(UriPartial.Authority);
    }
}
