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

public sealed class AdminWorkspaceAuthorizationTests
{
    [RequiresService("M365_TEST_POSTGRES")]
    public async Task CustomerAdminCannotAccessTheOwnerWorkspaceOrApi()
    {
        var connectionString = Environment.GetEnvironmentVariable("M365_TEST_POSTGRES")!;
        await using var connection = new NpgsqlConnection(connectionString);
        await connection.OpenAsync();
        var schema = "m365_portal_" + Guid.NewGuid().ToString("N");
        await using (var create = new NpgsqlCommand($"CREATE SCHEMA {schema}", connection))
            await create.ExecuteNonQueryAsync();
        try
        {
            var builder = new NpgsqlConnectionStringBuilder(connectionString) { SearchPath = schema };
            await using (var migrationDb = new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>()
                .UseNpgsql(builder.ConnectionString).Options))
            {
                await migrationDb.Database.MigrateAsync();
                migrationDb.LocalAdmins.Add(new LocalAdmin { Email = "test@example.invalid", PasswordHash = "unused", MustChangePassword = false });
                await migrationDb.SaveChangesAsync();
            }
            await using var factory = new SyntheticPortal(builder.ConnectionString, Guid.NewGuid());
            using var http = factory.CreateClient(new WebApplicationFactoryClientOptions
            {
                BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false
            });
            using var protectedList = await http.GetAsync("/api/v1/tenants");
            Assert.Equal(HttpStatusCode.Forbidden, protectedList.StatusCode);
            using var protectedPackages = await http.GetAsync("/api/v1/packages");
            Assert.Equal(HttpStatusCode.Forbidden, protectedPackages.StatusCode);
            using var protectedMutation = await http.PutAsJsonAsync($"/api/v1/tenants/{Guid.NewGuid()}/approvers",
                new { emails = new[] { "approver@example.invalid" } });
            Assert.Equal(HttpStatusCode.Forbidden, protectedMutation.StatusCode);
            using var protectedPage = await http.GetAsync("/admin");
            Assert.Equal(HttpStatusCode.Forbidden, protectedPage.StatusCode);
        }
        finally
        {
            await using var drop = new NpgsqlCommand($"DROP SCHEMA {schema} CASCADE", connection);
            await drop.ExecuteNonQueryAsync();
        }
    }

    private sealed class SyntheticPortal(string postgres, Guid tenantId) : WebApplicationFactory<M365Orchestrator.Web.Components.App>
    {
        protected override IHost CreateHost(IHostBuilder builder)
        {
            builder.ConfigureHostConfiguration(config => config.AddInMemoryCollection(new Dictionary<string, string?>
            {
                ["ConnectionStrings:Postgres"] = postgres,
                ["ConnectionStrings:Redis"] = Environment.GetEnvironmentVariable("M365_TEST_REDIS")
                    ?? "127.0.0.1:1,abortConnect=false,connectTimeout=100,syncTimeout=100",
                ["DataProtection:KeyDirectory"] = Path.Combine(Path.GetTempPath(), "m365-orchestrator-test-keys"),
                ["Entra:ClientId"] = Guid.NewGuid().ToString(),
                ["Entra:PublicOrigin"] = "https://localhost",
                ["OperatorAuth:HomeTenantId"] = Guid.NewGuid().ToString(),
                ["SyntheticTenantId"] = tenantId.ToString()
            }));
            return base.CreateHost(builder);
        }

        protected override void ConfigureWebHost(IWebHostBuilder builder)
        {
            builder.ConfigureServices(services =>
            {
                services.AddAuthentication(options =>
                {
                    options.DefaultScheme = "Synthetic";
                    options.DefaultChallengeScheme = "Synthetic";
                    options.DefaultForbidScheme = "Synthetic";
                }).AddScheme<AuthenticationSchemeOptions, SyntheticIdentity>("Synthetic", _ => { });
            });
        }
    }

    private sealed class SyntheticIdentity(IOptionsMonitor<AuthenticationSchemeOptions> options, ILoggerFactory logger,
        UrlEncoder encoder, IConfiguration configuration) : AuthenticationHandler<AuthenticationSchemeOptions>(options,
            logger, encoder)
    {
        protected override Task<AuthenticateResult> HandleAuthenticateAsync()
        {
            var claims = new[]
            {
                new Claim("tid", configuration["SyntheticTenantId"]!),
                new Claim("oid", "a4e41877-8e75-4b4e-86e9-b4be23b9cd44"),
                new Claim("roles", "CustomerAdmin"),
                new Claim(ClaimTypes.NameIdentifier, "synthetic-admin")
            };
            var principal = new ClaimsPrincipal(new ClaimsIdentity(claims, "Synthetic", "name", "roles"));
            return Task.FromResult(AuthenticateResult.Success(new AuthenticationTicket(principal, "Synthetic")));
        }
    }
}
