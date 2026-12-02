using System.Security.Claims;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text.Encodings.Web;
using System.Text.Json;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.WebUtilities;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Options;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Infrastructure.Entra;

namespace M365Orchestrator.Web.Auth;

internal static class SetupApi
{
    private const string LocalAdminIdClaim = "local_admin_id";

    public static IEndpointRouteBuilder MapSetupApi(this IEndpointRouteBuilder endpoints)
    {
        var setup = endpoints.MapGroup("/api/v1/setup");
        setup.MapGet("/token", (HttpContext http, IAntiforgery antiforgery) =>
            Results.Ok(new { requestToken = antiforgery.GetAndStoreTokens(http).RequestToken }));
        setup.MapGet("/status", StatusAsync);
        setup.MapPost("/bootstrap-login", LoginAsync).RequireRateLimiting("setup-login");
        setup.MapPost("/credentials", UpdateCredentialsAsync)
            .RequireAuthorization(policy => policy.RequireClaim("local_admin", "true"));
        setup.MapPost("/link-entra", LinkEntraAsync)
            .RequireAuthorization(policy => policy.RequireClaim("local_admin", "true"));
        setup.MapPost("/disable-local-password", DisableLocalPasswordAsync)
            .RequireAuthorization(policy => policy.RequireClaim("local_admin", "true"));
        setup.MapPost("/generate-cert", (HttpContext http, OrchestratorDb db, IConfiguration configuration,
            IDataProtectionProvider protection, IAntiforgery antiforgery, CancellationToken ct) =>
            GenerateCertificateAsync(http, db, configuration, protection, antiforgery, ct))
            .RequireAuthorization(EntraWebAuth.Owner);
        setup.MapPost("/upload-cert", UploadCertificateAsync)
            .RequireAuthorization(EntraWebAuth.Owner)
            .WithMetadata(new Microsoft.AspNetCore.Mvc.RequestSizeLimitAttribute(5 * 1024 * 1024))
            .DisableAntiforgery();
        setup.MapGet("/cert.cer", DownloadCertificateAsync).RequireAuthorization(EntraWebAuth.Owner);
        setup.MapGet("/secondary.cer", (IConfiguration configuration) => DownloadCertificate(configuration, "secondary"))
            .RequireAuthorization(EntraWebAuth.Owner);
        setup.MapGet("/certificate-status", CertificateStatusAsync).RequireAuthorization(EntraWebAuth.Owner);
        setup.MapPost("/generate-secondary-cert", GenerateSecondaryCertificateAsync).RequireAuthorization(EntraWebAuth.Owner);
        setup.MapPost("/activate-secondary-cert", ActivateSecondaryCertificateAsync).RequireAuthorization(EntraWebAuth.Owner);
        setup.MapPost("/activate-primary-cert", ActivatePrimaryCertificateAsync).RequireAuthorization(EntraWebAuth.Owner);
        setup.MapPost("/retire-primary-cert", RetirePrimaryCertificateAsync).RequireAuthorization(EntraWebAuth.Owner);
        setup.MapPost("/complete", CompleteAsync).RequireAuthorization(EntraWebAuth.Owner);
        return endpoints;
    }

    private static async Task<IResult> StatusAsync(HttpContext http, OrchestratorDb db, IConfiguration configuration,
        CancellationToken ct)
    {
        var admin = await CurrentAdminAsync(http.User, db, ct);
        var passwordEnabled = admin?.LocalPasswordEnabled
            ?? await db.LocalAdmins.AsNoTracking().AnyAsync(a => a.IsEnabled && a.LocalPasswordEnabled, ct);
        return Results.Ok(new
        {
            isAuthenticated = admin is not null,
            mustChangePassword = admin?.MustChangePassword ?? false,
            setupCompleted = await RuntimeSettings.GetBooleanAsync(db, "setup_completed", ct),
            hasCertificate = HasCertificate(configuration, "primary", "pfx"),
            email = admin?.Email,
            isEntraLinked = admin?.LinkedEntraOid is not null,
            localPasswordEnabled = passwordEnabled,
            isEntraSession = http.User.HasClaim("local_operator", "true")
        });
    }

    private static async Task<IResult> LoginAsync(HttpContext http, LoginInput input, OrchestratorDb db,
        IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        if (input.Email is null || input.Password is null || input.Email.Length > 254 || input.Password.Length > 1024)
            return Results.Unauthorized();
        var username = input.Email.Trim();
        LocalAdmin? admin;
        if (string.Equals(username, "admin", StringComparison.OrdinalIgnoreCase))
        {
            var bootstrapAdmins = await db.LocalAdmins.Where(a => a.IsEnabled && a.LocalPasswordEnabled
                    && a.MustChangePassword).Take(2).ToListAsync(ct);
            admin = bootstrapAdmins.Count == 1 ? bootstrapAdmins[0] : null;
        }
        else
        {
            var email = username.ToLowerInvariant();
            admin = await db.LocalAdmins.SingleOrDefaultAsync(a => a.Email == email && a.IsEnabled
                && a.LocalPasswordEnabled, ct);
        }
        if (admin is null)
        {
            LocalAdminCredentials.Verify(input.Password, "pbkdf2-sha512$600000$MTIzNDU2Nzg5MDEyMzQ1Ng==$MTIzNDU2Nzg5MDEyMzQ1Njc4OTAxMjM0NTY3ODkwMTIzNDU2Nzg5MDEyMzQ1Ng==");
            return Results.Unauthorized();
        }
        if (!LocalAdminCredentials.Verify(input.Password, admin.PasswordHash))
            return Results.Unauthorized();
        admin.LastLoginAt = DateTimeOffset.UtcNow;
        await db.SaveChangesAsync(ct);
        await SignInAsync(http, admin);
        return Results.Ok(new { mustChangePassword = admin.MustChangePassword });
    }

    private static async Task<IResult> UpdateCredentialsAsync(HttpContext http, CredentialsInput input,
        OrchestratorDb db, IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        var admin = await CurrentAdminAsync(http.User, db, ct);
        if (admin is null)
            return Results.Unauthorized();
        var email = input.Email?.Trim().ToLowerInvariant() ?? "";
        var password = input.Password ?? "";
        if (!string.Equals(password, input.ConfirmPassword, StringComparison.Ordinal))
            return Results.BadRequest(new { error = "The new passwords do not match." });
        if (!System.Net.Mail.MailAddress.TryCreate(email, out _) || password.Length is < 14 or > 1024
            || !password.Any(char.IsUpper) || !password.Any(char.IsLower) || !password.Any(char.IsDigit)
            || !password.Any(c => !char.IsLetterOrDigit(c)))
            return Results.BadRequest(new { error = "Use a valid email and a password with at least 14 characters, including upper and lower case letters, a number, and a symbol." });
        if (await db.LocalAdmins.AnyAsync(a => a.Id != admin.Id && a.Email == email, ct))
            return Results.Conflict(new { error = "That email is already assigned to another account." });
        if (!admin.MustChangePassword && (input.CurrentPassword is null
            || !LocalAdminCredentials.Verify(input.CurrentPassword, admin.PasswordHash)))
            return Results.BadRequest(new { error = "Current password is incorrect." });

        admin.Email = email;
        admin.PasswordHash = LocalAdminCredentials.Hash(password);
        admin.MustChangePassword = false;
        await db.SaveChangesAsync(ct);
        await SignInAsync(http, admin);
        return Results.Ok(new { email = admin.Email, mustChangePassword = false });
    }

    private static async Task<IResult> GenerateCertificateAsync(HttpContext http, OrchestratorDb db,
        IConfiguration configuration, IDataProtectionProvider protection, IAntiforgery antiforgery,
        CancellationToken ct)
        => await GenerateCertificateAsync("primary", http, db, configuration, protection, antiforgery, ct);

    private static async Task<IResult> GenerateSecondaryCertificateAsync(HttpContext http, OrchestratorDb db,
        IConfiguration configuration, IDataProtectionProvider protection, IAntiforgery antiforgery,
        CancellationToken ct)
        => await GenerateCertificateAsync("secondary", http, db, configuration, protection, antiforgery, ct);

    private static async Task<IResult> GenerateCertificateAsync(string slot, HttpContext http, OrchestratorDb db,
        IConfiguration configuration, IDataProtectionProvider protection, IAntiforgery antiforgery,
        CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        var directory = configuration["Entra:CertificateDirectory"] ?? "/data/certs";
        Directory.CreateDirectory(directory);
        var activeSlotPath = configuration["Entra:ActiveCertificateSlotFile"] ?? Path.Combine(directory, "active-slot");
        if (!File.Exists(activeSlotPath))
            WritePrivateFile(activeSlotPath, System.Text.Encoding.ASCII.GetBytes("Primary\n"));
        var pfxPath = Path.Combine(directory, $"entra_cert_{slot}.pfx");
        var cerPath = Path.Combine(directory, $"entra_cert_{slot}.cer");
        if (HasCertificate(configuration, slot, "pfx"))
            return Results.Conflict(new { error = $"A {slot} certificate already exists." });

        using var rsa = RSA.Create(3072);
        var request = new CertificateRequest("CN=M365Orchestrator", rsa,
            HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        request.CertificateExtensions.Add(new X509BasicConstraintsExtension(false, false, 0, true));
        request.CertificateExtensions.Add(new X509KeyUsageExtension(X509KeyUsageFlags.DigitalSignature, true));
        var now = DateTimeOffset.UtcNow;
        using var certificate = request.CreateSelfSigned(now.AddMinutes(-5), now.AddYears(2));
        var password = LocalAdminCredentials.GeneratePassword();
        WritePrivateFile(pfxPath, certificate.Export(X509ContentType.Pkcs12, password));
        WritePublicFile(cerPath, certificate.Export(X509ContentType.Cert));
        var encryptedPassword = protection.CreateProtector("M365Orchestrator.EntraCertificatePassword.v1").Protect(password);
        await RuntimeSettings.PutAsync(db, $"entra_certificate_password_{slot}", encryptedPassword, true,
            http.User.FindFirstValue("oid"), ct);
        await db.SaveChangesAsync(ct);
        var slotName = char.ToUpperInvariant(slot[0]) + slot[1..];
        configuration[$"Entra:{slotName}Password"] = password;
        configuration[$"Entra:{slotName}CertificatePath"] = pfxPath;
        configuration["Entra:CertificateDirectory"] = directory;
        return Results.Ok(new { thumbprint = certificate.Thumbprint, expiresAt = certificate.NotAfter.ToUniversalTime() });
    }

    private static async Task<IResult> UploadCertificateAsync(HttpRequest request, OrchestratorDb db,
        IConfiguration configuration, IDataProtectionProvider protection, IAntiforgery antiforgery,
        CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(request.HttpContext, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        if (!request.HasFormContentType)
            return Results.BadRequest(new { error = "Upload a PFX certificate file." });
        if (request.ContentLength is > 5 * 1024 * 1024)
            return Results.BadRequest(new { error = "The upload must be no larger than 4 MB." });
        var form = await request.ReadFormAsync(ct);
        var file = form.Files.GetFile("certificate");
        var password = form["password"].ToString();
        if (file is null || file.Length is <= 0 or > 4 * 1024 * 1024 || password.Length > 1024)
            return Results.BadRequest(new { error = "Choose a PFX file up to 4 MB and provide its password." });
        var bytes = new byte[(int)file.Length];
        await using (var stream = file.OpenReadStream())
        {
            var read = 0;
            while (read < bytes.Length)
            {
                var count = await stream.ReadAsync(bytes.AsMemory(read), ct);
                if (count == 0) return Results.BadRequest(new { error = "The uploaded PFX file was incomplete." });
                read += count;
            }
        }

        X509Certificate2 certificate;
        try { certificate = X509CertificateLoader.LoadPkcs12(bytes, password, X509KeyStorageFlags.EphemeralKeySet); }
        catch (CryptographicException)
        {
            CryptographicOperations.ZeroMemory(bytes);
            return Results.BadRequest(new { error = "The PFX file or password is invalid." });
        }
        CryptographicOperations.ZeroMemory(bytes);
        using (certificate)
        {
            if (!certificate.HasPrivateKey || certificate.NotBefore.ToUniversalTime() > DateTimeOffset.UtcNow
                || certificate.NotAfter.ToUniversalTime() <= DateTimeOffset.UtcNow
                || certificate.GetRSAPublicKey() is not { } rsa)
                return Results.BadRequest(new { error = "The PFX must contain a currently valid RSA certificate with its private key." });
            rsa.Dispose();

            var directory = configuration["Entra:CertificateDirectory"] ?? "/data/certs";
            Directory.CreateDirectory(directory);
            var pfxPath = Path.Combine(directory, "entra_cert_primary.pfx");
            var cerPath = Path.Combine(directory, "entra_cert_primary.cer");
            if (HasCertificate(configuration, "primary", "pfx"))
                return Results.Conflict(new { error = "A primary certificate already exists." });
            var activeSlotPath = configuration["Entra:ActiveCertificateSlotFile"] ?? Path.Combine(directory, "active-slot");
            if (!File.Exists(activeSlotPath))
                WritePrivateFile(activeSlotPath, System.Text.Encoding.ASCII.GetBytes("Primary\n"));

            var protectedPassword = LocalAdminCredentials.GeneratePassword();
            WritePrivateFile(pfxPath, certificate.Export(X509ContentType.Pkcs12, protectedPassword));
            WritePublicFile(cerPath, certificate.Export(X509ContentType.Cert));
            var encryptedPassword = protection.CreateProtector("M365Orchestrator.EntraCertificatePassword.v1").Protect(protectedPassword);
            await RuntimeSettings.PutAsync(db, "entra_certificate_password_primary", encryptedPassword, true,
                request.HttpContext.User.FindFirstValue("local_admin_id"), ct);
            await db.SaveChangesAsync(ct);
            configuration["Entra:PrimaryPassword"] = protectedPassword;
            configuration["Entra:PrimaryCertificatePath"] = pfxPath;
            configuration["Entra:CertificateDirectory"] = directory;
            return Results.Ok(new { thumbprint = certificate.Thumbprint, expiresAt = certificate.NotAfter.ToUniversalTime() });
        }
    }

    private static async Task<IResult> LinkEntraAsync(HttpContext http, OrchestratorDb db,
        IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        var admin = await CurrentAdminAsync(http.User, db, ct);
        if (admin is null)
            return Results.Unauthorized();
        return Results.Challenge(new AuthenticationProperties
        {
            RedirectUri = "/setup",
            Items = { ["link_local_admin_id"] = admin.Id.ToString("D") }
        }, [OpenIdConnectDefaults.AuthenticationScheme]);
    }

    private static async Task<IResult> DisableLocalPasswordAsync(HttpContext http, OrchestratorDb db,
        IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        if (!http.User.HasClaim("local_operator", "true"))
            return Results.BadRequest(new { error = "Sign in with the linked Entra account before disabling local password login." });
        var admin = await CurrentAdminAsync(http.User, db, ct);
        if (admin?.LinkedEntraOid is null || admin.LinkedEntraTid is null)
            return Results.BadRequest(new { error = "Link and verify an Entra account first." });
        admin.LocalPasswordEnabled = false;
        await db.SaveChangesAsync(ct);
        await http.SignOutAsync(CookieAuthenticationDefaults.AuthenticationScheme);
        return Results.Ok(new { localPasswordEnabled = false });
    }

    private static IResult DownloadCertificateAsync(IConfiguration configuration)
    {
        return DownloadCertificate(configuration, "primary");
    }

    private static IResult DownloadCertificate(IConfiguration configuration, string slot)
    {
        var path = CertificatePath(configuration, slot, "cer");
        return File.Exists(path) ? Results.File(path, "application/pkix-cert", slot == "secondary"
            ? "M365Orchestrator-Secondary.cer" : "M365Orchestrator.cer") : Results.NotFound();
    }

    private static IResult CertificateStatusAsync(IConfiguration configuration)
    {
        var directory = configuration["Entra:CertificateDirectory"] ?? "/data/certs";
        var marker = configuration["Entra:ActiveCertificateSlotFile"] ?? Path.Combine(directory, "active-slot");
        if (!File.Exists(marker) && File.Exists("/run/entra/active-slot"))
            marker = "/run/entra/active-slot";
        var active = File.Exists(marker) ? File.ReadAllText(marker).Trim() : "Primary";
        return Results.Ok(new { activeSlot = active,
            hasPrimary = HasCertificate(configuration, "primary", "pfx"),
            hasSecondary = HasCertificate(configuration, "secondary", "pfx") });
    }

    private static async Task<IResult> ActivateSecondaryCertificateAsync(HttpContext http, OrchestratorDb db,
        IConfiguration configuration, IEntraTokens tokens, IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        var directory = configuration["Entra:CertificateDirectory"] ?? "/data/certs";
        if (!HasCertificate(configuration, "secondary", "pfx")
            || !Guid.TryParse(configuration["OperatorAuth:HomeTenantId"], out var tenantId) || tenantId == Guid.Empty)
            return Results.BadRequest(new { error = "Generate a secondary certificate and configure the Entra home tenant first." });
        try { await tokens.GetForSlotAsync(tenantId, EntraCredentials.GraphOrigin, "Secondary", ct); }
        catch (Exception ex) when (ex is HttpRequestException or InvalidOperationException or IOException or CryptographicException)
        {
            return Results.BadRequest(new { error = "The secondary certificate could not acquire a token. Upload its public certificate to Entra and retry." });
        }
        WriteSlot(directory, configuration["Entra:ActiveCertificateSlotFile"], "Secondary");
        await RuntimeSettings.PutAsync(db, "active_certificate_slot", "Secondary", false,
            http.User.FindFirstValue("local_admin_id"), ct);
        await db.SaveChangesAsync(ct);
        return Results.Ok(new { activeSlot = "Secondary" });
    }

    private static async Task<IResult> ActivatePrimaryCertificateAsync(HttpContext http, OrchestratorDb db,
        IConfiguration configuration, IEntraTokens tokens, IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        var directory = configuration["Entra:CertificateDirectory"] ?? "/data/certs";
        if (!HasCertificate(configuration, "primary", "pfx")
            || !Guid.TryParse(configuration["OperatorAuth:HomeTenantId"], out var tenantId) || tenantId == Guid.Empty)
            return Results.BadRequest(new { error = "A primary certificate and configured Entra home tenant are required." });
        try { await tokens.GetForSlotAsync(tenantId, EntraCredentials.GraphOrigin, "Primary", ct); }
        catch (Exception ex) when (ex is HttpRequestException or InvalidOperationException or IOException or CryptographicException)
        {
            return Results.BadRequest(new { error = "The primary certificate could not acquire a token." });
        }
        WriteSlot(directory, configuration["Entra:ActiveCertificateSlotFile"], "Primary");
        await RuntimeSettings.PutAsync(db, "active_certificate_slot", "Primary", false,
            http.User.FindFirstValue("local_admin_id"), ct);
        await db.SaveChangesAsync(ct);
        return Results.Ok(new { activeSlot = "Primary" });
    }

    private static async Task<IResult> RetirePrimaryCertificateAsync(HttpContext http, OrchestratorDb db,
        IConfiguration configuration, IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        var directory = configuration["Entra:CertificateDirectory"] ?? "/data/certs";
        var marker = configuration["Entra:ActiveCertificateSlotFile"] ?? Path.Combine(directory, "active-slot");
        if (!File.Exists(marker) || !string.Equals(File.ReadAllText(marker).Trim(), "Secondary", StringComparison.OrdinalIgnoreCase))
            return Results.Conflict(new { error = "Activate and verify the secondary certificate before retiring primary." });
        if (!File.Exists(Path.Combine(directory, "entra_cert_primary.pfx"))
            && File.Exists(Path.Combine("/run/entra", "entra_cert_primary.pfx")))
            return Results.Conflict(new { error = "The primary certificate is supplied by a read-only secret mount. Remove it from that mount after verifying the secondary slot." });
        foreach (var extension in new[] { "pfx", "cer" })
        {
            var path = Path.Combine(directory, $"entra_cert_primary.{extension}");
            if (File.Exists(path)) File.Delete(path);
        }
        var setting = await db.SystemSettings.SingleOrDefaultAsync(s => s.Key == "entra_certificate_password_primary", ct);
        if (setting is not null) db.SystemSettings.Remove(setting);
        await db.SaveChangesAsync(ct);
        configuration["Entra:PrimaryPassword"] = null;
        configuration["Entra:PrimaryCertificatePath"] = null;
        return Results.Ok(new { retired = true });
    }

    private static void WriteSlot(string directory, string? configuredMarker, string slot)
    {
        Directory.CreateDirectory(directory);
        var marker = configuredMarker ?? Path.Combine(directory, "active-slot");
        WritePrivateFile(marker, System.Text.Encoding.ASCII.GetBytes(slot + "\n"));
    }

    private static bool HasCertificate(IConfiguration configuration, string slot, string extension) =>
        File.Exists(CertificatePath(configuration, slot, extension));

    private static string CertificatePath(IConfiguration configuration, string slot, string extension)
    {
        var path = Path.Combine(configuration["Entra:CertificateDirectory"] ?? "/data/certs",
            $"entra_cert_{slot}.{extension}");
        return File.Exists(path) ? path : Path.Combine("/run/entra", $"entra_cert_{slot}.{extension}");
    }

    private static async Task<IResult> CompleteAsync(HttpContext http, CompleteInput input, OrchestratorDb db,
        IConfiguration configuration, IEntraTokens tokens, IOptionsMonitorCache<OpenIdConnectOptions> oidcCache,
        IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        if (!Guid.TryParse(input.TenantId, out var tenantId) || tenantId == Guid.Empty
            || !Guid.TryParse(input.ClientId, out var clientId) || clientId == Guid.Empty)
            return Results.BadRequest(new { error = "Enter valid Entra tenant and application IDs." });
        var origin = $"{http.Request.Scheme}://{http.Request.Host}";
        if (!Uri.TryCreate(origin, UriKind.Absolute, out var parsed)
            || parsed.Scheme != Uri.UriSchemeHttps && !(parsed.Scheme == Uri.UriSchemeHttp && parsed.IsLoopback))
            return Results.BadRequest(new { error = "Setup requires HTTPS, except for localhost." });
        if (!HasCertificate(configuration, "primary", "pfx"))
            return Results.BadRequest(new { error = "Generate or upload an Entra application certificate first." });

        configuration["Entra:ClientId"] = clientId.ToString("D");
        configuration["OperatorAuth:HomeTenantId"] = tenantId.ToString("D");
        configuration["Entra:PublicOrigin"] = origin;
        try { await tokens.GetAsync(tenantId, EntraCredentials.GraphOrigin, ct); }
        catch (Exception ex) when (ex is HttpRequestException or InvalidOperationException or IOException)
        {
            return Results.BadRequest(new { error = "Entra connection test failed. Verify the tenant, client ID, certificate upload, and granted application permissions." });
        }

        await RuntimeSettings.PutAsync(db, "entra_client_id", clientId.ToString("D"), false,
            http.User.FindFirstValue("local_admin_id"), ct);
        await RuntimeSettings.PutAsync(db, "entra_home_tenant_id", tenantId.ToString("D"), false,
            http.User.FindFirstValue("local_admin_id"), ct);
        await RuntimeSettings.PutAsync(db, "entra_public_origin", origin, false,
            http.User.FindFirstValue("local_admin_id"), ct);
        await RuntimeSettings.PutAsync(db, "setup_completed", "true", false,
            http.User.FindFirstValue("local_admin_id"), ct);
        await db.SaveChangesAsync(ct);
        oidcCache.TryRemove(OpenIdConnectDefaults.AuthenticationScheme);
        return Results.LocalRedirect("/admin");
    }

    private static async Task<LocalAdmin?> CurrentAdminAsync(ClaimsPrincipal user, OrchestratorDb db, CancellationToken ct)
    {
        var id = user.FindFirstValue(LocalAdminIdClaim);
        return Guid.TryParse(id, out var adminId)
            ? await db.LocalAdmins.SingleOrDefaultAsync(a => a.Id == adminId && a.IsEnabled, ct)
            : null;
    }

    private static Task SignInAsync(HttpContext http, LocalAdmin admin)
    {
        var claims = new List<Claim>
        {
            new(LocalAdminIdClaim, admin.Id.ToString("D")),
            new(ClaimTypes.NameIdentifier, admin.Id.ToString("D")),
            new(ClaimTypes.Name, admin.Email),
            new(ClaimTypes.Email, admin.Email),
            new("local_admin", "true"),
            new("must_change_password", admin.MustChangePassword ? "true" : "false")
        };
        return http.SignInAsync(CookieAuthenticationDefaults.AuthenticationScheme,
            new ClaimsPrincipal(new ClaimsIdentity(claims, CookieAuthenticationDefaults.AuthenticationScheme)),
            new AuthenticationProperties { IsPersistent = true, AllowRefresh = false });
    }

    private static async Task<bool> ValidateCsrfAsync(HttpContext http, IAntiforgery antiforgery)
    {
        try { await antiforgery.ValidateRequestAsync(http); return true; }
        catch (AntiforgeryValidationException) { return false; }
    }

    private static void WritePrivateFile(string path, byte[] bytes)
    {
        var tempPath = path + ".tmp";
        File.WriteAllBytes(tempPath, bytes);
        if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(tempPath, UnixFileMode.UserRead | UnixFileMode.UserWrite);
        File.Move(tempPath, path, true);
    }

    private static void WritePublicFile(string path, byte[] bytes)
    {
        var tempPath = path + ".tmp";
        File.WriteAllBytes(tempPath, bytes);
        File.Move(tempPath, path, true);
    }

    private sealed record LoginInput(string? Email, string? Password);
    private sealed record CredentialsInput(string? Email, string? CurrentPassword, string? Password, string? ConfirmPassword);
    private sealed record CompleteInput(string TenantId, string ClientId);
}
