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
using M365Orchestrator.Web.Auth;
using Npgsql;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class AdminWorkspaceAuthorizationTests
{
    [RequiresService("M365_TEST_POSTGRES")]
    public async Task TenantOperatorCannotReadOrMutateAnUnassignedTenant()
    {
        var connectionString = Environment.GetEnvironmentVariable("M365_TEST_POSTGRES")!;
        await using var connection = new NpgsqlConnection(connectionString);
        await connection.OpenAsync();
        var schema = "m365_operator_scope_" + Guid.NewGuid().ToString("N");
        await using (var create = new NpgsqlCommand($"CREATE SCHEMA {schema}", connection))
            await create.ExecuteNonQueryAsync();
        try
        {
            var callerTenant = Guid.NewGuid();
            var assignedTenantId = Guid.NewGuid();
            var assignedTenant = new Tenant { TenantName = "Assigned", EntraTenantId = assignedTenantId };
            var otherTenant = new Tenant { TenantName = "Not assigned", EntraTenantId = Guid.NewGuid() };
            var builder = new NpgsqlConnectionStringBuilder(connectionString) { SearchPath = schema };
            await using (var db = new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>()
                .UseNpgsql(builder.ConnectionString).Options))
            {
                await db.Database.MigrateAsync();
                db.Tenants.AddRange(assignedTenant, otherTenant);
                db.Manifests.AddRange(
                    new WorkspaceManifest { TenantId = assignedTenant.Id, ResourceAlias = "ASSIGNED" },
                    new WorkspaceManifest { TenantId = otherTenant.Id, ResourceAlias = "PRIVATE" });
                await db.SaveChangesAsync();
            }

            await using var factory = new SyntheticPortal(builder.ConnectionString, callerTenant,
                EntraWebAuth.TenantOperator, assignedTenantId);
            using var http = factory.CreateClient(new WebApplicationFactoryClientOptions
                { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });

            var visible = await http.GetFromJsonAsync<TenantSummary[]>("/api/v1/tenants");
            Assert.Equal(new[] { assignedTenant.Id }, visible!.Select(item => item.Id).ToArray());
            var substituted = await http.GetFromJsonAsync<ManifestSummary[]>(
                $"/api/v1/manifests?tenantId={otherTenant.Id:D}");
            Assert.Empty(substituted!);
            using var privateReport = await http.GetAsync($"/api/v1/tenants/{otherTenant.Id:D}/governance-report");
            Assert.Equal(HttpStatusCode.NotFound, privateReport.StatusCode);

            using var sessionResponse = await http.GetAsync("/api/v1/session");
            var session = await sessionResponse.Content.ReadFromJsonAsync<SessionResponse>();
            using var mutation = new HttpRequestMessage(HttpMethod.Post,
                $"/api/v1/tenants/{otherTenant.Id:D}/health-check");
            mutation.Headers.Add("X-CSRF-TOKEN", session!.RequestToken);
            using var deniedMutation = await http.SendAsync(mutation);
            Assert.Equal(HttpStatusCode.NotFound, deniedMutation.StatusCode);
        }
        finally
        {
            await using var drop = new NpgsqlCommand($"DROP SCHEMA {schema} CASCADE", connection);
            await drop.ExecuteNonQueryAsync();
        }
    }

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
                migrationDb.LocalAdmins.Add(new LocalAdmin
                {
                    Email = "test@example.invalid", UserName = "test@example.invalid",
                    NormalizedEmail = "TEST@EXAMPLE.INVALID", NormalizedUserName = "TEST@EXAMPLE.INVALID",
                    PasswordHash = "unused", SecurityStamp = Guid.NewGuid().ToString("N"),
                    ConcurrencyStamp = Guid.NewGuid().ToString("N"), MustChangePassword = false
                });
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

    private sealed record TenantSummary(Guid Id);
    private sealed record ManifestSummary(Guid Id);
    private sealed record SessionResponse(string RequestToken);

    private sealed class SyntheticPortal(string postgres, Guid tenantId, string role = "CustomerAdmin",
        Guid? managedTenantId = null) : WebApplicationFactory<M365Orchestrator.Web.Components.App>
    {
        protected override IHost CreateHost(IHostBuilder builder)
        {
            var values = new Dictionary<string, string?>
            {
                ["ConnectionStrings:Postgres"] = postgres,
                ["ConnectionStrings:Redis"] = Environment.GetEnvironmentVariable("M365_TEST_REDIS")
                    ?? "127.0.0.1:1,abortConnect=false,connectTimeout=100,syncTimeout=100",
                ["DataProtection:KeyDirectory"] = Path.Combine(Path.GetTempPath(), "m365-orchestrator-test-keys"),
                ["Entra:ClientId"] = Guid.NewGuid().ToString(),
                ["Entra:PublicOrigin"] = "https://localhost",
                ["OperatorAuth:HomeTenantId"] = Guid.NewGuid().ToString(),
                ["SyntheticTenantId"] = tenantId.ToString(),
                ["SyntheticRole"] = role
            };
            if (managedTenantId is Guid managed)
            {
                values["OperatorAuth:TenantGrants:0:ManagedTenantId"] = managed.ToString();
                values["OperatorAuth:TenantGrants:0:OperatorTenantId"] = tenantId.ToString();
                values["OperatorAuth:TenantGrants:0:SubjectId"] = "a4e41877-8e75-4b4e-86e9-b4be23b9cd44";
                values["OperatorAuth:TenantGrants:0:Role"] = role;
            }
            builder.ConfigureHostConfiguration(config => config.AddInMemoryCollection(values));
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
                services.PostConfigure<AuthenticationOptions>(options =>
                {
                    options.DefaultScheme = "Synthetic";
                    options.DefaultAuthenticateScheme = "Synthetic";
                    options.DefaultChallengeScheme = "Synthetic";
                    options.DefaultForbidScheme = "Synthetic";
                });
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
                new Claim("roles", configuration["SyntheticRole"]!),
                new Claim(ClaimTypes.NameIdentifier, "synthetic-admin")
            };
            var principal = new ClaimsPrincipal(new ClaimsIdentity(claims, "Synthetic", "name", "roles"));
            return Task.FromResult(AuthenticateResult.Success(new AuthenticationTicket(principal, "Synthetic")));
        }
    }
}
