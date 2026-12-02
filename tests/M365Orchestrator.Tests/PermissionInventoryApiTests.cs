using System.Net;
using System.Net.Http.Json;
using System.Security.Claims;
using System.Text.Encodings.Web;
using System.Text.Json;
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
using M365Orchestrator.Workloads.SharePoint.TenantOperations;
using Npgsql;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class PermissionInventoryApiTests
{
    [RequiresService("M365_TEST_POSTGRES")]
    public async Task PermissionRegisterSeparatesObservedGrantsFromRequirementsAndScopesTenantAccess()
    {
        var postgres = Environment.GetEnvironmentVariable("M365_TEST_POSTGRES")!;
        await using var connection = new NpgsqlConnection(postgres);
        await connection.OpenAsync();
        var schema = "m365_permission_register_" + Guid.NewGuid().ToString("N");
        await using (var create = new NpgsqlCommand($"CREATE SCHEMA {schema}", connection)) await create.ExecuteNonQueryAsync();
        try
        {
            var builder = new NpgsqlConnectionStringBuilder(postgres) { SearchPath = schema };
            var managedTenantId = Guid.NewGuid();
            var tenant = new Tenant
            {
                EntraTenantId = managedTenantId,
                TenantName = "Managed tenant",
                ConsentStatus = "active",
                LastConsentAt = DateTimeOffset.UtcNow.AddDays(-3),
                LastHealthCheckAt = DateTimeOffset.UtcNow.AddMinutes(-10),
                GrantedScopesJson = JsonSerializer.Serialize(new[] { new GrantedScope("Microsoft Graph", "Directory.Read.All") })
            };
            var otherTenant = new Tenant { TenantName = "Unassigned tenant", EntraTenantId = Guid.NewGuid() };
            await using (var db = new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>()
                .UseNpgsql(builder.ConnectionString).Options))
            {
                await db.Database.MigrateAsync();
                db.Tenants.AddRange(tenant, otherTenant);
                db.Packages.Add(new Package
                {
                    Name = "Calendar widget",
                    SolutionId = Guid.NewGuid(),
                    Version = "1.0.0",
                    Sha256 = new string('a', 64),
                    PermissionRequestsJson = JsonSerializer.Serialize(new[]
                        { new PackagePermission("Microsoft Graph", "Sites.Selected") })
                });
                await db.SaveChangesAsync();
            }

            await using var factory = new PermissionPortal(builder.ConnectionString, managedTenantId);
            using var client = factory.CreateClient(new WebApplicationFactoryClientOptions
                { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });
            using var response = await client.GetAsync($"/api/v1/tenants/{tenant.Id:D}/permission-register");
            Assert.Equal(HttpStatusCode.OK, response.StatusCode);
            using var document = JsonDocument.Parse(await response.Content.ReadAsStringAsync());
            var root = document.RootElement;
            Assert.Equal("active", root.GetProperty("consentStatus").GetString());
            Assert.Equal("observed", root.GetProperty("grantObservationStatus").GetString());
            Assert.Equal("Directory.Read.All", root.GetProperty("observedGrants")[0].GetProperty("scope").GetString());
            Assert.True(root.GetProperty("grantsAsOf").ValueKind == JsonValueKind.String);

            var required = root.GetProperty("requiredPermissionsByWorkload").EnumerateArray()
                .Single(item => item.GetProperty("workloadType").GetString() == "sharepoint");
            Assert.Contains("Graph:Directory.Read.All", required.GetProperty("permissions").EnumerateArray()
                .Select(permission => permission.GetString()));

            Assert.False(root.GetProperty("packageRequestCatalogAvailable").GetBoolean());
            Assert.Empty(root.GetProperty("packagePermissionRequests").EnumerateArray());
            Assert.DoesNotContain("Sites.Selected", root.GetProperty("observedGrants").EnumerateArray()
                .Select(grant => grant.GetProperty("scope").GetString()));

            using var denied = await client.GetAsync($"/api/v1/tenants/{otherTenant.Id:D}/permission-register");
            Assert.Equal(HttpStatusCode.NotFound, denied.StatusCode);

            await using var ownerFactory = new PermissionPortal(builder.ConnectionString, managedTenantId, owner: true);
            using var ownerClient = ownerFactory.CreateClient(new WebApplicationFactoryClientOptions
                { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });
            using var ownerResponse = await ownerClient.GetAsync($"/api/v1/tenants/{tenant.Id:D}/permission-register");
            Assert.Equal(HttpStatusCode.OK, ownerResponse.StatusCode);
            using var ownerDocument = JsonDocument.Parse(await ownerResponse.Content.ReadAsStringAsync());
            var ownerRegister = ownerDocument.RootElement;
            Assert.True(ownerRegister.GetProperty("packageRequestCatalogAvailable").GetBoolean());
            var packageRequest = Assert.Single(ownerRegister.GetProperty("packagePermissionRequests").EnumerateArray());
            Assert.Equal("Calendar widget", packageRequest.GetProperty("name").GetString());
            Assert.Equal("Sites.Selected", packageRequest.GetProperty("permissions")[0].GetProperty("scope").GetString());
        }
        finally
        {
            await using var drop = new NpgsqlCommand($"DROP SCHEMA {schema} CASCADE", connection);
            await drop.ExecuteNonQueryAsync();
        }
    }

    private sealed class PermissionPortal(string postgres, Guid managedTenantId, bool owner = false)
        : WebApplicationFactory<M365Orchestrator.Web.Components.App>
    {
        private static readonly Guid OperatorTenant = Guid.Parse("d868e2f7-7238-4598-8d28-46056f917e81");
        private static readonly Guid Subject = Guid.Parse("55f27663-2f15-47ae-96fc-22db7268140f");

        protected override IHost CreateHost(IHostBuilder builder)
        {
            builder.ConfigureHostConfiguration(config => config.AddInMemoryCollection(new Dictionary<string, string?>
            {
                ["ConnectionStrings:Postgres"] = postgres,
                ["ConnectionStrings:Redis"] = Environment.GetEnvironmentVariable("M365_TEST_REDIS")
                    ?? "127.0.0.1:1,abortConnect=false,connectTimeout=100,syncTimeout=100",
                ["DataProtection:KeyDirectory"] = Path.Combine(Path.GetTempPath(), "m365-permission-register-tests"),
                ["Entra:ClientId"] = Guid.NewGuid().ToString(),
                ["Entra:PublicOrigin"] = "https://localhost",
                ["OperatorAuth:TenantGrants:0:ManagedTenantId"] = managedTenantId.ToString(),
                ["OperatorAuth:TenantGrants:0:OperatorTenantId"] = OperatorTenant.ToString(),
                ["OperatorAuth:TenantGrants:0:SubjectId"] = Subject.ToString(),
                ["OperatorAuth:TenantGrants:0:Role"] = EntraWebAuth.TenantViewer,
                ["SyntheticOwner"] = owner.ToString()
            }));
            return base.CreateHost(builder);
        }

        protected override void ConfigureWebHost(IWebHostBuilder builder)
        {
            builder.ConfigureServices(services =>
            {
                services.AddAuthentication(options =>
                    { options.DefaultScheme = "Synthetic"; options.DefaultChallengeScheme = "Synthetic"; })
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
                new Claim("tid", "d868e2f7-7238-4598-8d28-46056f917e81"),
                new Claim("oid", "55f27663-2f15-47ae-96fc-22db7268140f"),
                new Claim("roles", bool.Parse(configuration["SyntheticOwner"]!)
                    ? EntraWebAuth.Owner : EntraWebAuth.TenantViewer)
            };
            if (bool.Parse(configuration["SyntheticOwner"]!))
            {
                claims = [.. claims, new Claim("local_admin", "true"), new Claim("two_factor_enabled", "true"),
                    new Claim("must_change_password", "false")];
            }
            return Task.FromResult(AuthenticateResult.Success(new AuthenticationTicket(
                new ClaimsPrincipal(new ClaimsIdentity(claims, "Synthetic", "name", "roles")), "Synthetic")));
        }
    }
}
