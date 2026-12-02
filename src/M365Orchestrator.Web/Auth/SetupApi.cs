using System.Security.Claims;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using Microsoft.AspNetCore.Antiforgery;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.Identity;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Options;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Infrastructure.Entra;
using QRCoder;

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
        setup.MapPost("/bootstrap-credentials", UpdateBootstrapCredentialsAsync).RequireRateLimiting("setup-login");
        setup.MapGet("/mfa/enrollment", MfaEnrollmentAsync);
        setup.MapPost("/mfa/verify", VerifyMfaAsync).RequireRateLimiting("setup-login");
        setup.MapPost("/mfa/recovery", VerifyRecoveryCodeAsync).RequireRateLimiting("setup-login");
        setup.MapPost("/mfa/sign-out", SignOutForMfaAsync);
        setup.MapPost("/credentials", UpdateCredentialsAsync)
            .RequireAuthorization("LocalAdminMfa");
        setup.MapPost("/link-entra", LinkEntraAsync)
            .RequireAuthorization("LocalAdminMfa");
        setup.MapPost("/disable-local-password", DisableLocalPasswordAsync)
            .RequireAuthorization("LocalAdminMfa");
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
        var pending = await PendingAdminAsync(http, db, ct);
        var passwordEnabled = admin?.LocalPasswordEnabled
            ?? await db.LocalAdmins.AsNoTracking().AnyAsync(a => a.IsEnabled && a.LocalPasswordEnabled, ct);
        return Results.Ok(new
        {
            isAuthenticated = admin is not null,
            twoFactorEnabled = admin?.TwoFactorEnabled ?? false,
            mfaPending = pending is not null,
            mfaEnrollmentRequired = pending is { TwoFactorEnabled: false },
            mustChangePassword = admin?.MustChangePassword ?? pending?.MustChangePassword ?? false,
            setupCompleted = await RuntimeSettings.GetBooleanAsync(db, "setup_completed", ct),
            hasCertificate = HasCertificate(configuration, "primary", "pfx"),
            email = admin?.Email,
            isEntraLinked = admin?.LinkedEntraOid is not null,
            localPasswordEnabled = passwordEnabled,
            isEntraSession = http.User.HasClaim("local_operator", "true")
        });
    }

    private static async Task<IResult> SignOutForMfaAsync(HttpContext http, IAntiforgery antiforgery)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        await http.SignOutAsync(IdentityConstants.ApplicationScheme);
        await http.SignOutAsync(EntraWebAuth.MfaPendingScheme);
        return Results.Ok();
    }

    private static async Task<IResult> LoginAsync(HttpContext http, LoginInput input, OrchestratorDb db,
        UserManager<LocalAdmin> users, SignInManager<LocalAdmin> signIn, IAntiforgery antiforgery,
        CancellationToken ct)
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
            admin = await users.FindByEmailAsync(username.ToLowerInvariant());
        }
        if (admin is null || !admin.IsEnabled || !admin.LocalPasswordEnabled)
            return Results.Unauthorized();
        var result = await signIn.CheckPasswordSignInAsync(admin, input.Password, lockoutOnFailure: true);
        if (!result.Succeeded)
            return Results.Unauthorized();
        await http.SignOutAsync(IdentityConstants.ApplicationScheme);
        var pendingIdentity = new ClaimsIdentity([new Claim(ClaimTypes.NameIdentifier, admin.Id.ToString("D"))],
            EntraWebAuth.MfaPendingScheme);
        await http.SignInAsync(EntraWebAuth.MfaPendingScheme, new ClaimsPrincipal(pendingIdentity),
            new AuthenticationProperties { IsPersistent = false, AllowRefresh = false });
        return Results.Ok(new
        {
            mfaPending = true,
            mfaEnrollmentRequired = !admin.TwoFactorEnabled,
            mustChangePassword = admin.MustChangePassword
        });
    }

    private static async Task<IResult> MfaEnrollmentAsync(HttpContext http, OrchestratorDb db,
        UserManager<LocalAdmin> users, CancellationToken ct)
    {
        var admin = await PendingAdminAsync(http, db, ct);
        if (admin is null || admin.TwoFactorEnabled)
            return Results.Unauthorized();
        var key = await users.GetAuthenticatorKeyAsync(admin);
        if (string.IsNullOrEmpty(key))
        {
            var reset = await users.ResetAuthenticatorKeyAsync(admin);
            if (!reset.Succeeded) return Results.Problem("Authenticator setup could not be started.");
            key = await users.GetAuthenticatorKeyAsync(admin);
        }
        if (string.IsNullOrEmpty(key)) return Results.Problem("Authenticator setup could not be started.");
        http.Response.Headers.CacheControl = "no-store";
        var account = admin.Email ?? admin.UserName ?? "Owner";
        var payload = new PayloadGenerator.OneTimePassword
        {
            Secret = key,
            Issuer = "M365 Orchestrator",
            Label = account
        };
        using var qrCodeData = QRCodeGenerator.GenerateQrCode(payload);
        using var qrCode = new SvgQRCode(qrCodeData);
        return Results.Ok(new { sharedKey = key, account, qrCodeSvg = qrCode.GetGraphic() });
    }

    private static async Task<IResult> VerifyMfaAsync(HttpContext http, MfaCodeInput input, OrchestratorDb db,
        UserManager<LocalAdmin> users, SignInManager<LocalAdmin> signIn, IAntiforgery antiforgery,
        CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        var admin = await PendingAdminAsync(http, db, ct);
        if (admin is null || await users.IsLockedOutAsync(admin)) return Results.Unauthorized();
        var code = NormalizeTotp(input.Code);
        if (code.Length != 6 || !await users.VerifyTwoFactorTokenAsync(admin,
                TokenOptions.DefaultAuthenticatorProvider, code))
            return await FailedMfaAsync(users, admin);

        var enrolling = !admin.TwoFactorEnabled;
        if (enrolling)
        {
            var enabled = await users.SetTwoFactorEnabledAsync(admin, true);
            if (!enabled.Succeeded) return Results.Problem("Authenticator setup could not be completed.");
        }
        await users.ResetAccessFailedCountAsync(admin);
        var recoveryCodes = enrolling ? await users.GenerateNewTwoFactorRecoveryCodesAsync(admin, 10) : null;
        admin.LastLoginAt = DateTimeOffset.UtcNow;
        await db.SaveChangesAsync(ct);
        await CompleteMfaSignInAsync(http, signIn, admin);
        return Results.Ok(new { authenticated = true, recoveryCodes });
    }

    private static async Task<IResult> VerifyRecoveryCodeAsync(HttpContext http, RecoveryCodeInput input,
        OrchestratorDb db, UserManager<LocalAdmin> users, SignInManager<LocalAdmin> signIn,
        IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        var admin = await PendingAdminAsync(http, db, ct);
        if (admin is null || !admin.TwoFactorEnabled || await users.IsLockedOutAsync(admin))
            return Results.Unauthorized();
        var result = await users.RedeemTwoFactorRecoveryCodeAsync(admin, input.Code ?? "");
        if (!result.Succeeded) return await FailedMfaAsync(users, admin);
        await users.ResetAccessFailedCountAsync(admin);
        admin.LastLoginAt = DateTimeOffset.UtcNow;
        await db.SaveChangesAsync(ct);
        await CompleteMfaSignInAsync(http, signIn, admin);
        return Results.Ok(new { authenticated = true });
    }

    private static async Task<IResult> FailedMfaAsync(UserManager<LocalAdmin> users, LocalAdmin admin)
    {
        await users.AccessFailedAsync(admin);
        return Results.Unauthorized();
    }

    private static async Task CompleteMfaSignInAsync(HttpContext http, SignInManager<LocalAdmin> signIn,
        LocalAdmin admin)
    {
        await signIn.SignInAsync(admin, isPersistent: true);
        await http.SignOutAsync(EntraWebAuth.MfaPendingScheme);
    }

    private static string NormalizeTotp(string? code) =>
        new((code ?? "").Where(char.IsAsciiDigit).ToArray());

    private static async Task<LocalAdmin?> PendingAdminAsync(HttpContext http, OrchestratorDb db,
        CancellationToken ct)
    {
        var result = await http.AuthenticateAsync(EntraWebAuth.MfaPendingScheme);
        var id = result.Principal?.FindFirstValue(ClaimTypes.NameIdentifier);
        return result.Succeeded && Guid.TryParse(id, out var adminId)
            ? await db.LocalAdmins.SingleOrDefaultAsync(a => a.Id == adminId && a.IsEnabled, ct)
            : null;
    }

    private static async Task<IResult> UpdateCredentialsAsync(HttpContext http, CredentialsInput input,
        OrchestratorDb db, UserManager<LocalAdmin> users, SignInManager<LocalAdmin> signIn,
        IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        var admin = await CurrentAdminAsync(http.User, db, ct);
        if (admin is null)
            return Results.Unauthorized();
        return await SaveCredentialsAsync(admin, input, db, users, signIn, ct);
    }

    private static async Task<IResult> UpdateBootstrapCredentialsAsync(HttpContext http, CredentialsInput input,
        OrchestratorDb db, UserManager<LocalAdmin> users, IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        var admin = await PendingAdminAsync(http, db, ct);
        if (admin is null || !admin.MustChangePassword || !admin.LocalPasswordEnabled
            || await users.IsLockedOutAsync(admin))
            return Results.Unauthorized();
        return await SaveCredentialsAsync(admin, input, db, users, null, ct);
    }

    private static async Task<IResult> SaveCredentialsAsync(LocalAdmin admin, CredentialsInput input,
        OrchestratorDb db, UserManager<LocalAdmin> users, SignInManager<LocalAdmin>? signIn,
        CancellationToken ct)
    {
        var email = input.Email?.Trim().ToLowerInvariant() ?? "";
        var password = input.Password ?? "";
        if (!string.Equals(password, input.ConfirmPassword, StringComparison.Ordinal))
            return Results.BadRequest(new { error = "The new passwords do not match." });
        if (!System.Net.Mail.MailAddress.TryCreate(email, out _) || password.Length > 1024)
            return Results.BadRequest(new { error = "Enter a valid email address and password." });
        var existing = await users.FindByEmailAsync(email);
        if (existing is not null && existing.Id != admin.Id)
            return Results.Conflict(new { error = "That email is already assigned to another account." });
        if (!admin.MustChangePassword && input.CurrentPassword is null)
            return Results.BadRequest(new { error = "Enter your current password." });
        await using var transaction = await db.Database.BeginTransactionAsync(ct);
        var passwordResult = admin.MustChangePassword
            ? await ResetPasswordAsync(users, admin, password)
            : await users.ChangePasswordAsync(admin, input.CurrentPassword!, password);
        if (!passwordResult.Succeeded)
            return Results.BadRequest(new { error = IdentityErrorMessage(passwordResult) });
        var emailResult = await users.SetEmailAsync(admin, email);
        var nameResult = emailResult.Succeeded ? await users.SetUserNameAsync(admin, email) : emailResult;
        if (!emailResult.Succeeded || !nameResult.Succeeded)
            return Results.BadRequest(new { error = "The Owner email could not be saved." });
        admin.MustChangePassword = false;
        admin.LocalPasswordEnabled = true;
        var updateResult = await users.UpdateAsync(admin);
        if (!updateResult.Succeeded)
            return Results.BadRequest(new { error = "The Owner account could not be saved." });
        await transaction.CommitAsync(ct);
        if (signIn is not null) await signIn.RefreshSignInAsync(admin);
        return Results.Ok(new { email = admin.Email, mustChangePassword = false });
    }

    private static async Task<IdentityResult> ResetPasswordAsync(UserManager<LocalAdmin> users,
        LocalAdmin admin, string password)
    {
        var token = await users.GeneratePasswordResetTokenAsync(admin);
        return await users.ResetPasswordAsync(admin, token, password);
    }

    private static string IdentityErrorMessage(IdentityResult result)
    {
        if (result.Errors.Any(error => error.Code == "PasswordTooShort"))
            return "Use at least 14 characters. Any character mix is accepted.";
        return "The password could not be updated. Check the current password and try again.";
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
        UserManager<LocalAdmin> users, SignInManager<LocalAdmin> signIn,
        IAntiforgery antiforgery, CancellationToken ct)
    {
        if (!await ValidateCsrfAsync(http, antiforgery))
            return Results.BadRequest(new { error = "Request token is invalid. Reload and retry." });
        if (!http.User.HasClaim("local_operator", "true"))
            return Results.BadRequest(new { error = "Sign in with the linked Entra account before disabling local password login." });
        var admin = await CurrentAdminAsync(http.User, db, ct);
        if (admin?.LinkedEntraOid is null || admin.LinkedEntraTid is null)
            return Results.BadRequest(new { error = "Link and verify an Entra account first." });
        var result = await users.RemovePasswordAsync(admin);
        if (!result.Succeeded)
            return Results.BadRequest(new { error = "Local password sign-in could not be disabled." });
        admin.LocalPasswordEnabled = false;
        await db.SaveChangesAsync(ct);
        await signIn.SignOutAsync();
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
        catch (Exception ex) when (ex is HttpRequestException or TenantAuthorizationException or InvalidOperationException or IOException or CryptographicException)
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
        catch (Exception ex) when (ex is HttpRequestException or TenantAuthorizationException or InvalidOperationException or IOException or CryptographicException)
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
        catch (Exception ex) when (ex is HttpRequestException or TenantAuthorizationException or InvalidOperationException or IOException)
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
    private sealed record MfaCodeInput(string? Code);
    private sealed record RecoveryCodeInput(string? Code);
    private sealed record CredentialsInput(string? Email, string? CurrentPassword, string? Password, string? ConfirmPassword);
    private sealed record CompleteInput(string TenantId, string ClientId);
}
