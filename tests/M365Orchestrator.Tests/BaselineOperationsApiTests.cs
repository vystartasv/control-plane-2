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
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Web.Auth;
using Npgsql;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class BaselineOperationsApiTests
{
    [RequiresService("M365_TEST_POSTGRES")]
    public async Task PreviewReturnsPerTenantValidationAndPrepareCreatesOnlyPendingManifests()
    {
        var postgres = Environment.GetEnvironmentVariable("M365_TEST_POSTGRES")!;
        await using var connection = new NpgsqlConnection(postgres);
        await connection.OpenAsync();
        var schema = "m365_baseline_" + Guid.NewGuid().ToString("N");
        await using (var create = new NpgsqlCommand($"CREATE SCHEMA {schema}", connection)) await create.ExecuteNonQueryAsync();
        try
        {
            var builder = new NpgsqlConnectionStringBuilder(postgres) { SearchPath = schema };
            var operatorTenantId = Guid.NewGuid();
            var managedTenant = new Tenant { EntraTenantId = Guid.NewGuid(), TenantName = "Managed tenant",
                DefaultDomain = "managed.example.invalid", SpoRootUrl = "https://managed.sharepoint.com", ConsentStatus = "active" };
            var otherTenant = new Tenant { EntraTenantId = Guid.NewGuid(), TenantName = "Other tenant",
                DefaultDomain = "other.example.invalid", SpoRootUrl = "https://other.sharepoint.com", ConsentStatus = "active" };
            await using (var db = new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>().UseNpgsql(builder.ConnectionString).Options))
            {
                await db.Database.MigrateAsync();
                db.Tenants.AddRange(managedTenant, otherTenant);
                await db.SaveChangesAsync();
            }

            await using var factory = new BaselinePortal(builder.ConnectionString, operatorTenantId, managedTenant.EntraTenantId);
            using var client = factory.CreateClient(new WebApplicationFactoryClientOptions
                { BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false });
            var session = await client.GetFromJsonAsync<SessionResponse>("/api/v1/session");
            client.DefaultRequestHeaders.Add("X-CSRF-TOKEN", session!.RequestToken);

            var request = new BaselineRequest("project-room", [
                new(managedTenant.Id, "Operations", "wrong-prefix", "owner@managed.example.invalid", "backup@managed.example.invalid"),
                new(otherTenant.Id, "Operations", "PRJ-OPS", "owner@other.example.invalid", "backup@other.example.invalid")
            ]);
            using var previewResponse = await client.PostAsJsonAsync("/api/v1/baselines/preview", request);
            Assert.Equal(HttpStatusCode.OK, previewResponse.StatusCode);
            var preview = await previewResponse.Content.ReadFromJsonAsync<PreviewResponse>();
            Assert.Equal(2, preview!.Tenants.Length);
            Assert.False(Assert.Single(preview.Tenants, item => item.TenantId == managedTenant.Id).IsValid);
            Assert.Contains("PRJ-", string.Join(' ', Assert.Single(preview.Tenants, item => item.TenantId == managedTenant.Id).Errors), StringComparison.OrdinalIgnoreCase);
            Assert.Contains("scope", string.Join(' ', Assert.Single(preview.Tenants, item => item.TenantId == otherTenant.Id).Errors), StringComparison.OrdinalIgnoreCase);

            using var prepareResponse = await client.PostAsJsonAsync("/api/v1/baselines/prepare", new BaselineRequest("project-room", [
                new(managedTenant.Id, "Operations", "PRJ-OPS", "owner@managed.example.invalid", "backup@managed.example.invalid")
            ]));
            Assert.Equal(HttpStatusCode.OK, prepareResponse.StatusCode);
            var prepared = await prepareResponse.Content.ReadFromJsonAsync<PrepareResponse>();
            var preparedTenant = Assert.Single(prepared!.Tenants);
            Assert.True(preparedTenant.IsValid, preparedTenant.Error);
            Assert.Equal("pending_approval", preparedTenant.Prepared!.ApprovalStatus);

            await using var verify = new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>().UseNpgsql(builder.ConnectionString).Options);
            var manifest = await verify.Manifests.SingleAsync(m => m.TenantId == managedTenant.Id);
            Assert.Equal("pending_approval", manifest.ApprovalStatus);
            Assert.Empty(await verify.Jobs.ToListAsync());
            var audit = await verify.AuditLogs.SingleAsync(a => a.WorkspaceManifestId == manifest.Id);
            Assert.Equal("prepare_baseline", audit.Step);
        }
        finally
        {
            await using var drop = new NpgsqlCommand($"DROP SCHEMA {schema} CASCADE", connection);
            await drop.ExecuteNonQueryAsync();
        }
    }

    private sealed record BaselineRequest(string TemplateId, TargetInput[] Tenants);
    private sealed record TargetInput(Guid TenantId, string Title, string Alias, string Owner, string BackupOwner);
    private sealed record SessionResponse(string RequestToken);
    private sealed record PreviewResponse(PreviewTenant[] Tenants);
    private sealed record PreviewTenant(Guid TenantId, bool IsValid, string[] Errors);
    private sealed record PrepareResponse(PreparedResult[] Tenants);
    private sealed record PreparedResult(bool IsValid, PreparedTenant? Prepared, string? Error);
    private sealed record PreparedTenant(Guid TenantId, string ApprovalStatus);

    private sealed class BaselinePortal(string postgres, Guid operatorTenant, Guid managedTenant) : WebApplicationFactory<M365Orchestrator.Web.Components.App>
    {
        private static readonly Guid Subject = Guid.Parse("e4e64e4a-d6c2-43ef-96ca-0d5d43c8182a");

        protected override IHost CreateHost(IHostBuilder builder)
        {
            builder.ConfigureHostConfiguration(config => config.AddInMemoryCollection(new Dictionary<string, string?>
            {
                ["ConnectionStrings:Postgres"] = postgres,
                ["ConnectionStrings:Redis"] = Environment.GetEnvironmentVariable("M365_TEST_REDIS") ?? "127.0.0.1:1,abortConnect=false,connectTimeout=100,syncTimeout=100",
                ["DataProtection:KeyDirectory"] = Path.Combine(Path.GetTempPath(), "m365-baseline-test-keys"),
                ["Entra:ClientId"] = Guid.NewGuid().ToString(), ["Entra:PublicOrigin"] = "https://localhost",
                ["OperatorAuth:TenantGrants:0:ManagedTenantId"] = managedTenant.ToString(),
                ["OperatorAuth:TenantGrants:0:OperatorTenantId"] = operatorTenant.ToString(),
                ["OperatorAuth:TenantGrants:0:SubjectId"] = Subject.ToString(),
                ["OperatorAuth:TenantGrants:0:Role"] = EntraWebAuth.TenantOperator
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
                new Claim("tid", configuration["OperatorAuth:TenantGrants:0:OperatorTenantId"]!),
                new Claim("oid", "e4e64e4a-d6c2-43ef-96ca-0d5d43c8182a"),
                new Claim("roles", EntraWebAuth.TenantOperator)
            };
            return Task.FromResult(AuthenticateResult.Success(new AuthenticationTicket(
                new ClaimsPrincipal(new ClaimsIdentity(claims, "Synthetic", "name", "roles")), "Synthetic")));
        }
    }
}
