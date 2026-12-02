using System.Security.Cryptography;
using Microsoft.AspNetCore.Identity;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;

namespace M365Orchestrator.Web.Auth;

internal static class LocalAdminCredentials
{
    public static string GeneratePassword()
    {
        const string upper = "ABCDEFGHJKLMNPQRSTUVWXYZ";
        const string lower = "abcdefghijkmnopqrstuvwxyz";
        const string digits = "23456789";
        const string all = upper + lower + digits;
        char[] chars =
        [
            upper[RandomNumberGenerator.GetInt32(upper.Length)],
            lower[RandomNumberGenerator.GetInt32(lower.Length)],
            digits[RandomNumberGenerator.GetInt32(digits.Length)],
            .. Enumerable.Range(0, 21).Select(_ => all[RandomNumberGenerator.GetInt32(all.Length)])
        ];
        for (var i = chars.Length - 1; i > 0; i--)
        {
            var j = RandomNumberGenerator.GetInt32(i + 1);
            (chars[i], chars[j]) = (chars[j], chars[i]);
        }
        var value = new string(chars);
        return string.Join('-', Enumerable.Range(0, 6).Select(i => value.Substring(i * 4, 4)));
    }
}

internal static class BootstrapAdminInitializer
{
    public static async Task InitializeAsync(OrchestratorDb db, IConfiguration configuration,
        UserManager<LocalAdmin> users, RoleManager<IdentityRole<Guid>> roles,
        ILogger logger, CancellationToken ct)
    {
        await using var tx = await db.Database.BeginTransactionAsync(ct);
        await db.Database.ExecuteSqlRawAsync("SELECT pg_advisory_xact_lock(48676082)", ct);
        if (!await roles.RoleExistsAsync(EntraWebAuth.Owner))
        {
            var roleResult = await roles.CreateAsync(new IdentityRole<Guid>(EntraWebAuth.Owner));
            if (!roleResult.Succeeded) throw new InvalidOperationException("Could not initialize the Owner role.");
        }

        var existing = await db.LocalAdmins.ToListAsync(ct);
        if (existing.Count > 0)
        {
            foreach (var existingAdmin in existing.Where(a => a.IsEnabled))
            {
                if (!await users.IsInRoleAsync(existingAdmin, EntraWebAuth.Owner))
                {
                    var result = await users.AddToRoleAsync(existingAdmin, EntraWebAuth.Owner);
                    if (!result.Succeeded) throw new InvalidOperationException("Could not assign the Owner role.");
                }
            }
            await tx.CommitAsync(ct);
            return;
        }

        var email = (configuration["BOOTSTRAP_ADMIN_EMAIL"] ?? "admin@localhost").Trim().ToLowerInvariant();
        var password = configuration["BOOTSTRAP_ADMIN_PASSWORD"] ?? LocalAdminCredentials.GeneratePassword();
        if (!System.Net.Mail.MailAddress.TryCreate(email, out _) || password.Length < 16)
            throw new InvalidOperationException("Bootstrap admin email must be valid and its password at least 16 characters.");

        var bootstrapAdmin = new LocalAdmin { UserName = "admin", Email = email, LockoutEnabled = true };
        var create = await users.CreateAsync(bootstrapAdmin, password);
        if (!create.Succeeded)
            throw new InvalidOperationException("Could not initialize bootstrap Owner account: " + string.Join(", ", create.Errors.Select(e => e.Code)));
        var assign = await users.AddToRoleAsync(bootstrapAdmin, EntraWebAuth.Owner);
        if (!assign.Succeeded) throw new InvalidOperationException("Could not assign the bootstrap Owner role.");
        db.SystemSettings.Add(new SystemSetting { Key = "setup_completed", ValueJson = "false" });
        await db.SaveChangesAsync(ct);
        await tx.CommitAsync(ct);

        logger.LogWarning("{Banner}", $"\n====================================================================\n M365Orchestrator First-Time Setup Ready!\n Open:     {configuration["Entra:PublicOrigin"] ?? "http://localhost:8080"}/setup\n Login:    admin\n Password: {password}\n The password is one-time; create the Owner account immediately.\n====================================================================");
    }
}
