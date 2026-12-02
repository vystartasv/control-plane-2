using System.Security.Claims;
using Microsoft.AspNetCore.Identity;
using Microsoft.Extensions.Options;
using M365Orchestrator.Domain;

namespace M365Orchestrator.Web.Auth;

internal sealed class LocalAdminClaimsPrincipalFactory(UserManager<LocalAdmin> users,
    RoleManager<IdentityRole<Guid>> roles, IOptions<IdentityOptions> options)
    : UserClaimsPrincipalFactory<LocalAdmin, IdentityRole<Guid>>(users, roles, options)
{
    protected override async Task<ClaimsIdentity> GenerateClaimsAsync(LocalAdmin user)
    {
        var identity = await base.GenerateClaimsAsync(user);
        identity.AddClaim(new Claim("local_admin", "true"));
        identity.AddClaim(new Claim("local_admin_id", user.Id.ToString("D")));
        identity.AddClaim(new Claim("must_change_password", user.MustChangePassword ? "true" : "false"));
        identity.AddClaim(new Claim("two_factor_enabled", user.TwoFactorEnabled ? "true" : "false"));
        return identity;
    }
}
