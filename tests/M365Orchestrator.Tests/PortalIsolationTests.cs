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
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Options;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Worker;
using Npgsql;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class PortalIsolationTests
{
    [RequiresService("M365_TEST_POSTGRES")]
    public async Task CustomerCannotReadOrMutateAnotherTenantAndPostRequiresAntiforgery()
    {
        var connectionString = Environment.GetEnvironmentVariable("M365_TEST_POSTGRES")!;
        await using var connection = new NpgsqlConnection(connectionString);
        await connection.OpenAsync();
        var schema = "m365_portal_" + Guid.NewGuid().ToString("N");
        await using (var create = new NpgsqlCommand($"CREATE SCHEMA {schema}", connection))
            await create.ExecuteNonQueryAsync();
        try
        {
            var first = new Tenant { EntraTenantId = Guid.NewGuid(), TenantName = "First", ConsentStatus = "active",
                MetadataJson = "{\"spoAdminUrlOverride\":\"https://internal-host.example.invalid\"}" };
            var second = new Tenant { EntraTenantId = Guid.NewGuid(), TenantName = "Second", ConsentStatus = "active" };
            var firstManifest = new WorkspaceManifest
            {
                TenantId = first.Id, TargetResourceUri = "https://first.sharepoint.com/sites/one",
                ManifestJson = """
                    {"schemaVersion":"1.0","workloadType":"sharepoint","title":"Workspace","template":"CommunicationSite",
                     "siteUrl":"https://first.sharepoint.com/sites/one","siteAlias":"one"}
                    """
            };
            var secondManifest = new WorkspaceManifest { TenantId = second.Id, TargetResourceUri = "https://second.sharepoint.com/sites/one" };
            var firstJob = new Job { TenantId = first.Id, WorkspaceManifestId = firstManifest.Id, JobType = JobTypes.Reconcile, Status = "failed_terminal" };
            var secondJob = new Job { TenantId = second.Id, WorkspaceManifestId = secondManifest.Id, JobType = JobTypes.Reconcile, Status = "failed_terminal" };
            var builder = new NpgsqlConnectionStringBuilder(connectionString) { SearchPath = schema };
            await using (var migrationDb = new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>()
                .UseNpgsql(builder.ConnectionString).Options))
            {
                await migrationDb.Database.MigrateAsync();
                migrationDb.SystemSettings.Add(new SystemSetting { Key = "setup_completed", ValueJson = "true" });
                migrationDb.LocalAdmins.Add(new LocalAdmin { Email = "test@example.invalid", PasswordHash = "unused" });
                await migrationDb.SaveChangesAsync();
            }
            await using var factory = new SyntheticPortal(builder.ConnectionString, first.EntraTenantId);
            await using (var scope = factory.Services.CreateAsyncScope())
            {
                var db = scope.ServiceProvider.GetRequiredService<OrchestratorDb>();
                db.AddRange(first, second, firstManifest, secondManifest, firstJob, secondJob);
                db.AuditLogs.Add(new AuditLog { TenantId = first.Id, JobId = firstJob.Id, ActorType = "operator", ActorId = "operator-object-id" });
                db.AuditLogs.Add(new AuditLog { TenantId = second.Id, JobId = secondJob.Id, ActorType = "system_worker" });
                await db.SaveChangesAsync();
            }

            using var http = factory.CreateClient(new WebApplicationFactoryClientOptions
            {
                BaseAddress = new Uri("https://localhost"), AllowAutoRedirect = false
            });
            using var onboarding = await http.GetAsync("/onboarding");
            Assert.Equal(HttpStatusCode.OK, onboarding.StatusCode);
            Assert.Contains("Connect", await onboarding.Content.ReadAsStringAsync());
            using var operatorPage = await http.GetAsync("/admin");
            Assert.Equal(HttpStatusCode.Forbidden, operatorPage.StatusCode);
            await ExpectOnlyAsync(http, "/api/v1/tenants", first.Id);
            var tenantViews = await http.GetFromJsonAsync<JsonElement[]>("/api/v1/tenants");
            var tenantView = Assert.Single(tenantViews!);
            Assert.False(tenantView.TryGetProperty("metadataJson", out _));
            await ExpectOnlyAsync(http, "/api/v1/manifests", firstManifest.Id);
            await ExpectOnlyAsync(http, "/api/v1/jobs", firstJob.Id);
            var audit = await http.GetFromJsonAsync<JsonElement[]>("/api/v1/audit-logs");
            var auditView = Assert.Single(audit!);
            Assert.Equal(first.Id, auditView.GetProperty("tenantId").GetGuid());
            Assert.Equal(JsonValueKind.Null, auditView.GetProperty("actorId").ValueKind);
            using var pdf = await http.GetAsync($"/api/v1/tenants/{first.Id}/governance-report.pdf");
            Assert.Equal(HttpStatusCode.OK, pdf.StatusCode);
            Assert.Equal("application/pdf", pdf.Content.Headers.ContentType?.MediaType);
            Assert.StartsWith("%PDF-1.4", System.Text.Encoding.ASCII.GetString(await pdf.Content.ReadAsByteArrayAsync()));
            using var hidden = await http.GetAsync($"/api/v1/jobs/{secondJob.Id}");
            Assert.Equal(HttpStatusCode.NotFound, hidden.StatusCode);
            using var unsafePost = await http.PostAsync($"/api/v1/jobs/{firstJob.Id}/retry", null);
            Assert.Equal(HttpStatusCode.BadRequest, unsafePost.StatusCode);
            using var unsafePut = await http.PutAsJsonAsync($"/api/v1/tenants/{first.Id}/approvers", new { emails = new[] { "approver@first.example" } });
            Assert.Equal(HttpStatusCode.BadRequest, unsafePut.StatusCode);
            using var operatorSettings = await http.GetAsync("/api/v1/settings");
            Assert.Equal(HttpStatusCode.Forbidden, operatorSettings.StatusCode);
            var session = await http.GetFromJsonAsync<JsonElement>("/api/v1/session");
            http.DefaultRequestHeaders.Add("X-CSRF-TOKEN", session.GetProperty("requestToken").GetString());
            using var inaccessiblePost = await http.PostAsync($"/api/v1/jobs/{secondJob.Id}/retry", null);
            Assert.Equal(HttpStatusCode.NotFound, inaccessiblePost.StatusCode);
            using var inaccessibleManifest = await http.PostAsync($"/api/v1/manifests/{secondManifest.Id}/plan", null);
            Assert.Equal(HttpStatusCode.NotFound, inaccessibleManifest.StatusCode);
            using var ownApprovers = await http.PutAsJsonAsync($"/api/v1/tenants/{first.Id}/approvers", new { emails = new[] { "approver@first.example" } });
            Assert.Equal(HttpStatusCode.OK, ownApprovers.StatusCode);
            using var inaccessiblePut = await http.PutAsJsonAsync($"/api/v1/tenants/{second.Id}/approvers", new { emails = new[] { "approver@second.example" } });
            Assert.Equal(HttpStatusCode.NotFound, inaccessiblePut.StatusCode);
            using var ownPost = await http.PostAsync($"/api/v1/jobs/{firstJob.Id}/retry", null);
            Assert.Equal(HttpStatusCode.Accepted, ownPost.StatusCode);
            using var unauthorizedPackageList = await http.GetAsync("/api/v1/packages");
            Assert.Equal(HttpStatusCode.Forbidden, unauthorizedPackageList.StatusCode);
            using var invalidLifecycle = await http.PostAsJsonAsync($"/api/v1/manifests/{firstManifest.Id}/lifecycle",
                new { lockState = "Unlock", archiveOnExpiry = true });
            Assert.Equal(HttpStatusCode.BadRequest, invalidLifecycle.StatusCode);
            Assert.Contains("archiveOnExpiry requires reviewDueAt", await invalidLifecycle.Content.ReadAsStringAsync());

            using var fixtureSpec = JsonDocument.Parse("""
                {"workloadType":"fixture","resource":"urn:fixture:workspace","alias":"workspace"}
                """);
            var spec = fixtureSpec.RootElement;
            using var foreignFixture = await http.PostAsJsonAsync("/api/v1/manifests", new { tenantId = second.Id, spec });
            Assert.Equal(HttpStatusCode.NotFound, foreignFixture.StatusCode);
            using var ownFixture = await http.PostAsJsonAsync("/api/v1/manifests", new { tenantId = first.Id, spec });
            Assert.Equal(HttpStatusCode.OK, ownFixture.StatusCode);
            var saved = (await ownFixture.Content.ReadFromJsonAsync<WorkspaceManifest>())!;
            Assert.Equal("urn:fixture:workspace", saved.TargetResourceUri);
            using var capture = await http.PostAsJsonAsync($"/api/v1/tenants/{first.Id}/capture",
                new { siteUrl = saved.TargetResourceUri, workloadType = "fixture" });
            Assert.Equal(HttpStatusCode.Accepted, capture.StatusCode);
            var captureId = (await capture.Content.ReadFromJsonAsync<JsonElement>()).GetProperty("id").GetGuid();

            await using var workerScope = factory.Services.CreateAsyncScope();
            var dbForWorker = workerScope.ServiceProvider.GetRequiredService<OrchestratorDb>();
            var registry = workerScope.ServiceProvider.GetRequiredService<WorkloadRegistry>();
            var processor = new JobProcessor(dbForWorker, new OrchestratorStore(dbForWorker), registry, null!, null!);
            var captureJob = await dbForWorker.Jobs.SingleAsync(j => j.Id == captureId);
            Assert.Equal("fixture", captureJob.WorkloadType);
            var captured = Assert.IsType<JsonElement>((await processor.RunAsync(captureJob, first, default)).Value);
            Assert.Equal(saved.TargetResourceUri, captured.GetProperty("resource").GetString());

            var manifestForWorker = await dbForWorker.Manifests.SingleAsync(m => m.Id == saved.Id);
            manifestForWorker.ApprovalStatus = "approved";
            await dbForWorker.SaveChangesAsync();
            var reconcile = new Job
            {
                TenantId = first.Id, WorkspaceManifestId = saved.Id, JobType = JobTypes.Reconcile, WorkloadType = "fixture",
                PayloadJson = JsonSerializer.Serialize(new ManifestJobInput(saved.DesiredHash)), Mode = "plan"
            };
            var provider = Assert.IsType<FixtureProvider>(registry.Get("fixture"));
            var planned = await processor.RunAsync(reconcile, first, default);
            Assert.Equal("create", JsonSerializer.SerializeToElement(planned.Value).GetProperty("Changes")[0].GetProperty("Action").GetString());
            Assert.Equal(0, provider.Writes);
            reconcile.Mode = "apply";
            Assert.Equal("succeeded", (await processor.RunAsync(reconcile, first, default)).Status);
            Assert.Equal("succeeded", (await processor.RunAsync(reconcile, first, default)).Status);
            Assert.Equal(1, provider.Writes);
        }
        finally
        {
            await using var drop = new NpgsqlCommand($"DROP SCHEMA {schema} CASCADE", connection);
            await drop.ExecuteNonQueryAsync();
        }
    }

    private static async Task ExpectOnlyAsync(HttpClient http, string endpoint, Guid id)
    {
        var response = await http.GetFromJsonAsync<JsonElement[]>(endpoint);
        Assert.Equal(id, Assert.Single(response!).GetProperty("id").GetGuid());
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
                services.AddScoped<IM365WorkloadProvider, FixtureProvider>();
                services.AddAuthentication(options =>
                {
                    options.DefaultScheme = "Synthetic";
                    options.DefaultChallengeScheme = "Synthetic";
                    options.DefaultForbidScheme = "Synthetic";
                }).AddScheme<AuthenticationSchemeOptions, SyntheticIdentity>("Synthetic", _ => { });
            });
        }
    }

    private sealed class FixtureProvider : IM365WorkloadProvider
    {
        public string WorkloadType => "fixture";
        public IReadOnlyList<string> RequiredPermissions => [];
        public int Writes { get; private set; }

        public Task<ValidationResult> ValidateManifestAsync(JsonElement spec, CancellationToken ct) =>
            Task.FromResult(new ValidationResult([]));

        public ManifestTarget GetManifestTarget(TenantContext tenant, JsonElement spec) =>
            new(spec.GetProperty("resource").GetString()!, spec.GetProperty("alias").GetString()!);

        public string NormalizeCaptureTarget(TenantContext tenant, string targetResourceUri) => targetResourceUri;

        public Task<JsonElement> CaptureStateAsync(TenantContext tenant, string targetResourceUri, CancellationToken ct) =>
            Task.FromResult(JsonSerializer.SerializeToElement(new { resource = targetResourceUri }));

        public Task<bool> SiteAliasExistsAsync(TenantContext tenant, string alias, CancellationToken ct) => Task.FromResult(false);

        public Task<PlanResult> PlanAsync(TenantContext tenant, WorkspaceManifest manifest, CancellationToken ct) =>
            Task.FromResult(new PlanResult(Writes == 0 ? [new("resource", "create", manifest.TargetResourceUri)] : []));

        public async Task<ApplyResult> ApplyAsync(TenantContext tenant, WorkspaceManifest manifest, CancellationToken ct)
        {
            var plan = await PlanAsync(tenant, manifest, ct);
            Writes += plan.Changes.Count;
            return new(plan.Changes);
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
