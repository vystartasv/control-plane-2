using System.Net;
using System.Security.Claims;
using System.Text.Encodings.Web;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Hosting;
using Microsoft.AspNetCore.Mvc.Testing;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Web.Auth;
using Npgsql;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class TenantAuditExportTests
{
    [RequiresService("M365_TEST_POSTGRES")]
    public async Task AuditExportIncludesOnlySelectedTenantAndRequestedTimeRange()
    {
        var postgres = Environment.GetEnvironmentVariable("M365_TEST_POSTGRES")!;
        await using var connection = new NpgsqlConnection(postgres);
        await connection.OpenAsync();
        var schema = "m365_audit_export_" + Guid.NewGuid().ToString("N");
        await using (var create = new NpgsqlCommand($"CREATE SCHEMA {schema}", connection)) await create.ExecuteNonQueryAsync();
        try
        {
            var builder = new NpgsqlConnectionStringBuilder(postgres) { SearchPath = schema };
            var assigned = new Tenant { EntraTenantId = Guid.NewGuid(), TenantName = "Assigned tenant" };
            var other = new Tenant { EntraTenantId = Guid.NewGuid(), TenantName = "Other tenant" };
            var start = DateTimeOffset.UtcNow.AddDays(-2);
            var end = DateTimeOffset.UtcNow.AddDays(1);
            await using (var db = new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>()
                .UseNpgsql(builder.ConnectionString).Options))
            {
                await db.Database.MigrateAsync();
                db.Tenants.AddRange(assigned, other);
                db.AuditLogs.AddRange(
                    new AuditLog { TenantId = assigned.Id, CreatedAt = start, Step = "included", Action = "read" },
                    new AuditLog { TenantId = assigned.Id, CreatedAt = end, Step = "exclusive_end", Action = "read" },
                    new AuditLog { TenantId = other.Id, CreatedAt = start, Step = "other_tenant", Action = "read" },
                    new AuditLog { TenantId = assigned.Id, CreatedAt = start.AddMinutes(1), Step = "formula", Action = "=HYPERLINK(\"https://example.invalid\")" });
                await db.SaveChangesAsync();
            }

            await using var factory = new AuditPortal(builder.ConnectionString, Guid.NewGuid(), assigned.EntraTenantId);
            using var client = factory.CreateClient(new WebApplicationFactoryClientOptions
                { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });
            var from = Uri.EscapeDataString(start.ToString("O"));
            var to = Uri.EscapeDataString(end.ToString("O"));
            using var response = await client.GetAsync($"/api/v1/tenants/{assigned.Id:D}/audit-export.csv?from={from}&to={to}");
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);
            Assert.StartsWith("text/csv", response.Content.Headers.ContentType!.MediaType);
            var csv = await response.Content.ReadAsStringAsync();
            Assert.Contains("included", csv);
            Assert.Contains("'=HYPERLINK", csv);
            Assert.DoesNotContain("exclusive_end", csv);
            Assert.DoesNotContain("other_tenant", csv);

            using var denied = await client.GetAsync($"/api/v1/tenants/{other.Id:D}/audit-export.csv?from={from}&to={to}");
            Assert.Equal(HttpStatusCode.NotFound, denied.StatusCode);
        }
        finally
        {
            await using var drop = new NpgsqlCommand($"DROP SCHEMA {schema} CASCADE", connection);
            await drop.ExecuteNonQueryAsync();
        }
    }

    private sealed class AuditPortal(string postgres, Guid operatorTenant, Guid managedTenant)
        : WebApplicationFactory<M365Orchestrator.Web.Components.App>
    {
        private static readonly Guid Subject = Guid.Parse("7e3af9ca-3efa-4895-9456-a065e6e89cd5");

        protected override IHost CreateHost(IHostBuilder builder)
        {
            builder.ConfigureHostConfiguration(config => config.AddInMemoryCollection(new Dictionary<string, string?>
            {
                ["ConnectionStrings:Postgres"] = postgres,
                ["ConnectionStrings:Redis"] = Environment.GetEnvironmentVariable("M365_TEST_REDIS")
                    ?? "127.0.0.1:1,abortConnect=false,connectTimeout=100,syncTimeout=100",
                ["DataProtection:KeyDirectory"] = Path.Combine(Path.GetTempPath(), "m365-audit-test-keys"),
                ["Entra:ClientId"] = Guid.NewGuid().ToString(), ["Entra:PublicOrigin"] = "https://localhost",
                ["OperatorAuth:TenantGrants:0:ManagedTenantId"] = managedTenant.ToString(),
                ["OperatorAuth:TenantGrants:0:OperatorTenantId"] = operatorTenant.ToString(),
                ["OperatorAuth:TenantGrants:0:SubjectId"] = Subject.ToString(),
                ["OperatorAuth:TenantGrants:0:Role"] = EntraWebAuth.TenantViewer
            }));
            return base.CreateHost(builder);
        }

        protected override void ConfigureWebHost(IWebHostBuilder builder)
        {
            builder.ConfigureServices(services =>
            {
                services.AddAuthentication(options => { options.DefaultScheme = "Synthetic"; options.DefaultChallengeScheme = "Synthetic"; })
                    .AddScheme<AuthenticationSchemeOptions, SyntheticIdentity>("Synthetic", _ => { });
                services.PostConfigure<AuthenticationOptions>(options =>
                    { options.DefaultScheme = "Synthetic"; options.DefaultAuthenticateScheme = "Synthetic"; });
            });
        }
    }

    private sealed class SyntheticIdentity(IOptionsMonitor<AuthenticationSchemeOptions> options, ILoggerFactory logger,
        UrlEncoder encoder, IConfiguration configuration) : AuthenticationHandler<AuthenticationSchemeOptions>(options, logger, encoder)
    {
        protected override Task<AuthenticateResult> HandleAuthenticateAsync()
        {
            var claims = new[]
            {
                new Claim("tid", configuration["OperatorAuth:TenantGrants:0:OperatorTenantId"]!),
                new Claim("oid", "7e3af9ca-3efa-4895-9456-a065e6e89cd5"),
                new Claim("roles", EntraWebAuth.TenantViewer)
            };
            return Task.FromResult(AuthenticateResult.Success(new AuthenticationTicket(
                new ClaimsPrincipal(new ClaimsIdentity(claims, "Synthetic", "name", "roles")), "Synthetic")));
        }
    }
}
