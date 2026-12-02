using System.Net;
using System.Net.Http.Json;
using System.Security.Claims;
using System.Text.Encodings.Web;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Mvc.Testing;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Options;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using Npgsql;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class OwnerHomeApiTests
{
    [RequiresService("M365_TEST_POSTGRES")]
    public async Task OwnerHomeAggregatesScopedRowsAndRequiresOwner()
    {
        var postgres = Environment.GetEnvironmentVariable("M365_TEST_POSTGRES")!;
        await using var connection = new NpgsqlConnection(postgres);
        await connection.OpenAsync();
        var schema = "m365_owner_home_" + Guid.NewGuid().ToString("N");
        await using (var create = new NpgsqlCommand($"CREATE SCHEMA {schema}", connection)) await create.ExecuteNonQueryAsync();
        try
        {
            var builder = new NpgsqlConnectionStringBuilder(postgres) { SearchPath = schema };
            var tenant = new Tenant { TenantName = "Awaiting consent", DefaultDomain = "example.invalid", ConsentStatus = "pending_consent" };
            var other = new Tenant { TenantName = "Other", EntraTenantId = Guid.NewGuid() };
            var now = DateTimeOffset.UtcNow;
            await using (var db = new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>().UseNpgsql(builder.ConnectionString).Options))
            {
                await db.Database.MigrateAsync();
                db.Tenants.AddRange(tenant, other);
                db.Manifests.AddRange(
                    new WorkspaceManifest { TenantId = tenant.Id, TargetResourceUri = "https://example.invalid/sites/one", ApprovalStatus = "pending_approval", LastDriftStatus = "drifted", AttestationStatus = "overdue", ReviewDueAt = now.AddDays(30) },
                    new WorkspaceManifest { TenantId = tenant.Id, TargetResourceUri = "https://example.invalid/sites/two", ReviewDueAt = now.AddDays(-1) },
                    new WorkspaceManifest { TenantId = other.Id, ApprovalStatus = "pending_approval" });
                db.Jobs.AddRange(
                    new Job { TenantId = tenant.Id, Status = "queued" },
                    new Job { TenantId = tenant.Id, Status = "running" },
                    new Job { TenantId = tenant.Id, Status = "failed_terminal", CreatedAt = now.AddDays(-7).AddMinutes(1) },
                    new Job { TenantId = tenant.Id, Status = "dead_letter", CreatedAt = now.AddDays(-8) });
                db.AuditLogs.Add(new AuditLog { TenantId = tenant.Id, CreatedAt = now });
                await db.SaveChangesAsync();
            }

            await using var factory = new OwnerHomePortal(builder.ConnectionString);
            using var client = factory.CreateClient(new WebApplicationFactoryClientOptions { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });
            var result = await client.GetFromJsonAsync<OwnerHomeResponse>("/api/v1/owner-home");
            Assert.Equal(2, result!.Tenants.Length);
            var summary = Assert.Single(result.Tenants, item => item.TenantId == tenant.Id);
            Assert.Equal(tenant.Id, summary.TenantId);
            Assert.Equal("pending_consent", summary.ConsentStatus);
            Assert.Equal(2, summary.WorkspaceCount);
            Assert.Equal(1, summary.PendingApprovalCount);
            Assert.Equal(1, summary.DriftedCount);
            Assert.Equal(1, summary.OverdueAttestationCount);
            Assert.Equal(1, summary.ReviewsDueNext30DaysCount);
            Assert.Equal(2, summary.ActiveJobCount);
            Assert.Equal(1, summary.FailedJobCountLast7Days);
            Assert.NotNull(summary.LatestAuditAt);

            await using var nonOwnerFactory = new NonOwnerPortal(builder.ConnectionString);
            using var nonOwner = nonOwnerFactory.CreateClient(new WebApplicationFactoryClientOptions
                { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });
            using var denied = await nonOwner.GetAsync("/api/v1/owner-home");
            Assert.Equal(HttpStatusCode.Forbidden, denied.StatusCode);

            await using (var services = factory.Services.CreateAsyncScope())
            {
                var db = services.ServiceProvider.GetRequiredService<OrchestratorDb>();
                await db.AuditLogs.ExecuteDeleteAsync();
                await db.Jobs.ExecuteDeleteAsync();
                await db.Manifests.ExecuteDeleteAsync();
                await db.Tenants.ExecuteDeleteAsync();
            }
            var empty = await client.GetFromJsonAsync<OwnerHomeResponse>("/api/v1/owner-home");
            Assert.Empty(empty!.Tenants);
        }
        finally
        {
            await using var drop = new NpgsqlCommand($"DROP SCHEMA {schema} CASCADE", connection);
            await drop.ExecuteNonQueryAsync();
        }
    }

    private sealed record OwnerHomeResponse(OwnerHomeTenant[] Tenants);
    private sealed record OwnerHomeTenant(Guid TenantId, string ConsentStatus, int WorkspaceCount, int PendingApprovalCount,
        int DriftedCount, int OverdueAttestationCount, int ReviewsDueNext30DaysCount, int ActiveJobCount,
        int FailedJobCountLast7Days, DateTimeOffset? LatestAuditAt);

    private abstract class TestPortal(string postgres, bool owner) : WebApplicationFactory<M365Orchestrator.Web.Components.App>
    {
        protected override IHost CreateHost(IHostBuilder builder)
        {
            builder.ConfigureHostConfiguration(config => config.AddInMemoryCollection(new Dictionary<string, string?>
            {
                ["ConnectionStrings:Postgres"] = postgres,
                ["ConnectionStrings:Redis"] = "127.0.0.1:1,abortConnect=false,connectTimeout=100,syncTimeout=100",
                ["DataProtection:KeyDirectory"] = Path.Combine(Path.GetTempPath(), "m365-owner-home-test-keys"),
                ["Entra:ClientId"] = Guid.NewGuid().ToString(), ["Entra:PublicOrigin"] = "https://localhost",
                ["OperatorAuth:HomeTenantId"] = Guid.NewGuid().ToString(), ["SyntheticOwner"] = owner.ToString()
            }));
            return base.CreateHost(builder);
        }

        protected override void ConfigureWebHost(IWebHostBuilder builder) => builder.ConfigureServices(services =>
        {
            services.AddAuthentication(options => { options.DefaultScheme = "Synthetic"; options.DefaultChallengeScheme = "Synthetic"; })
                .AddScheme<AuthenticationSchemeOptions, SyntheticIdentity>("Synthetic", _ => { });
            services.PostConfigure<AuthenticationOptions>(options => { options.DefaultScheme = "Synthetic"; options.DefaultAuthenticateScheme = "Synthetic"; });
        });
    }

    private sealed class OwnerHomePortal(string postgres) : TestPortal(postgres, true) { }
    private sealed class NonOwnerPortal(string postgres) : TestPortal(postgres, false) { }

    private sealed class SyntheticIdentity(IOptionsMonitor<AuthenticationSchemeOptions> options, ILoggerFactory logger,
        UrlEncoder encoder, IConfiguration config) : AuthenticationHandler<AuthenticationSchemeOptions>(options, logger, encoder)
    {
        protected override Task<AuthenticateResult> HandleAuthenticateAsync()
        {
            var claims = new List<Claim> { new("tid", Guid.NewGuid().ToString()), new("oid", Guid.NewGuid().ToString()) };
            if (bool.Parse(config["SyntheticOwner"]!))
            {
                claims.Add(new Claim("roles", "Owner"));
                claims.Add(new Claim("local_admin", "true"));
                claims.Add(new Claim("two_factor_enabled", "true"));
                claims.Add(new Claim("must_change_password", "false"));
            }
            return Task.FromResult(AuthenticateResult.Success(new AuthenticationTicket(
                new ClaimsPrincipal(new ClaimsIdentity(claims, "Synthetic", "name", "roles")), "Synthetic")));
        }
    }
}
