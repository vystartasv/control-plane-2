using System.Security.Cryptography;
using System.Text;
using Microsoft.AspNetCore.WebUtilities;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;

namespace M365Orchestrator.Web.Auth;

internal static class LocalAdminCredentials
{
    private const int Iterations = 600_000;
    private const int SaltSize = 16;
    private const int HashSize = 32;

    public static string GeneratePassword() => WebEncoders.Base64UrlEncode(RandomNumberGenerator.GetBytes(15));

    public static string Hash(string password)
    {
        var salt = RandomNumberGenerator.GetBytes(SaltSize);
        var hash = Rfc2898DeriveBytes.Pbkdf2(password, salt, Iterations, HashAlgorithmName.SHA512, HashSize);
        return $"pbkdf2-sha512${Iterations}${Convert.ToBase64String(salt)}${Convert.ToBase64String(hash)}";
    }

    public static bool Verify(string password, string encoded)
    {
        var parts = encoded.Split('$');
        if (parts.Length != 4 || parts[0] != "pbkdf2-sha512" ||
            !int.TryParse(parts[1], out var iterations) || iterations is < 100_000 or > 2_000_000)
            return false;
        try
        {
            var salt = Convert.FromBase64String(parts[2]);
            var expected = Convert.FromBase64String(parts[3]);
            var actual = Rfc2898DeriveBytes.Pbkdf2(password, salt, iterations, HashAlgorithmName.SHA512, expected.Length);
            return CryptographicOperations.FixedTimeEquals(actual, expected);
        }
        catch (FormatException) { return false; }
    }
}

internal static class BootstrapAdminInitializer
{
    public static async Task InitializeAsync(OrchestratorDb db, IConfiguration configuration,
        ILogger logger, CancellationToken ct)
    {
        await using var tx = await db.Database.BeginTransactionAsync(ct);
        await db.Database.ExecuteSqlRawAsync("SELECT pg_advisory_xact_lock(48676082)", ct);
        if (await db.LocalAdmins.AnyAsync(ct))
        {
            await tx.CommitAsync(ct);
            return;
        }

        var email = (configuration["BOOTSTRAP_ADMIN_EMAIL"] ?? "admin@localhost").Trim().ToLowerInvariant();
        var password = configuration["BOOTSTRAP_ADMIN_PASSWORD"] ?? LocalAdminCredentials.GeneratePassword();
        if (!System.Net.Mail.MailAddress.TryCreate(email, out _) || password.Length < 16)
            throw new InvalidOperationException("Bootstrap admin email must be valid and its password at least 16 characters.");

        db.LocalAdmins.Add(new LocalAdmin { Email = email, PasswordHash = LocalAdminCredentials.Hash(password) });
        await db.SaveChangesAsync(ct);
        db.SystemSettings.Add(new SystemSetting { Key = "setup_completed", ValueJson = "false" });
        await db.SaveChangesAsync(ct);
        await tx.CommitAsync(ct);

        logger.LogWarning("{Banner}", $"\n====================================================================\n M365Orchestrator First-Time Setup Ready!\n Open:     {configuration["Entra:PublicOrigin"] ?? "http://localhost:8080"}/setup\n Login:    admin\n Password: {password}\n The password is one-time; create the Owner account immediately.\n====================================================================");
    }
}
