using System.Net;
using System.Text.Json;
using Microsoft.Extensions.Configuration;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Worker;
using Npgsql;
using StackExchange.Redis;
using Xunit;

namespace M365Orchestrator.Tests;

public sealed class QueueTests
{
    [Fact]
    public void RetryAfterSetsMinimumDelayAndAuthorizationFailureStops()
    {
        var throttle = new WorkloadHttpException("Throttled", HttpStatusCode.TooManyRequests, TimeSpan.FromMinutes(7));
        Assert.Equal(("failed_retriable", TimeSpan.FromMinutes(7)), RetryPolicy.Classify(throttle, 1, 6));
        Assert.Equal(("dead_letter", TimeSpan.Zero), RetryPolicy.Classify(throttle, 6, 6));
        Assert.Equal(("failed_terminal", TimeSpan.Zero), RetryPolicy.Classify(
            new WorkloadHttpException("Denied", HttpStatusCode.Forbidden), 1, 6));
        Assert.True(RetryPolicy.IsTenantAuthorizationFailure(new WorkloadHttpException("Denied", HttpStatusCode.Forbidden)));
        Assert.True(RetryPolicy.IsTenantAuthorizationFailure(new TenantAuthorizationException()));
        Assert.False(RetryPolicy.IsTenantAuthorizationFailure(new WorkloadHttpException("Throttled", HttpStatusCode.TooManyRequests)));
    }

    [Fact]
    public void OperationalNoticesRequireAllowlistedDestinationsAndCarryTenantContext()
    {
        var tenant = new Tenant
        {
            TenantName = "Operations tenant", EntraTenantId = Guid.NewGuid(),
            DefaultApproversJson = "[\"owner@example.invalid\"]"
        };
        var job = new Job { TenantId = tenant.Id, JobType = JobTypes.Onboard };
        var values = new Dictionary<string, string?>
        {
            ["Entra:PublicOrigin"] = "https://orchestrator.example",
            ["Notifications:ApproverWebhookUrl"] = "https://hooks.example/ops",
            ["Notifications:AllowedWebhookUrls:0"] = "https://hooks.example/ops",
            ["Notifications:AllowedEmailRecipients:0"] = "owner@example.invalid",
            ["Notifications:SmtpHost"] = "smtp.example",
            ["Notifications:SmtpPort"] = "587",
            ["Notifications:SmtpUsername"] = "user",
            ["Notifications:SmtpPassword"] = "secret",
            ["Notifications:FromAddress"] = "orchestrator@example.invalid"
        };
        var config = new ConfigurationBuilder().AddInMemoryCollection(values).Build();

        var notices = OperationalNotifications.Build(tenant, job, "failed_terminal", "Consent is missing.", config);

        Assert.Equal(2, notices.Count);
        var webhook = Assert.IsType<OperationalWebhookPayload>(Assert.Single(notices, notice => notice.JobType == "NOTIFY_WEBHOOK").Payload);
        Assert.Equal(tenant.Id, webhook.TenantId);
        Assert.Equal(tenant.EntraTenantId, webhook.EntraTenantId);
        Assert.Equal("Operations tenant", webhook.TenantName);
        Assert.Equal(job.Id, webhook.SourceJobId);
        Assert.Equal(JobTypes.Onboard, webhook.SourceJobType);
        Assert.Equal("health_check_error", webhook.Event);
        Assert.Equal("failed_terminal", webhook.Status);
        Assert.Equal("https://orchestrator.example/admin#jobs", webhook.AdminUrl);
        Assert.Equal(new[] { "owner@example.invalid" }, webhook.Recipients);

        var email = Assert.IsType<OperationalEmailPayload>(Assert.Single(notices, notice => notice.JobType == "NOTIFY_EMAIL").Payload);
        Assert.Equal(new[] { "owner@example.invalid" }, email.Recipients);
        Assert.Contains(tenant.Id.ToString("D"), email.Body);
        Assert.Contains(tenant.EntraTenantId.ToString("D"), email.Body);
        Assert.Contains(job.Id.ToString("D"), email.Body);
        Assert.Contains("Consent is missing.", email.Body);
        Assert.Contains("https://orchestrator.example/admin#jobs", email.Body);
        Assert.DoesNotContain("secret", JsonSerializer.Serialize(email));
    }

    [Fact]
    public void OperationalNoticesSkipRetriesRecursiveFailuresAndUnallowlistedTargets()
    {
        var tenant = new Tenant { TenantName = "Tenant", DefaultApproversJson = "[]" };
        var job = new Job { TenantId = tenant.Id, JobType = JobTypes.Reconcile };
        var config = new ConfigurationBuilder().AddInMemoryCollection(new Dictionary<string, string?>
        {
            ["Notifications:ApproverWebhookUrl"] = "https://hooks.example/not-allowed"
        }).Build();

        Assert.Empty(OperationalNotifications.Build(tenant, job, "failed_retriable", "Temporary", config));
        Assert.Empty(OperationalNotifications.Build(tenant, new Job { TenantId = tenant.Id, JobType = "NOTIFY_WEBHOOK" },
            "failed_terminal", "Delivery failed", config));
        Assert.Empty(OperationalNotifications.Build(tenant, job, "failed_terminal", "Failure", config));
    }

    [Fact]
    public void ManifestHashIsCanonicalAndRejectsDuplicateObjectKeys()
    {
        using var original = JsonDocument.Parse("""{"title":"Workspace","data":{"x":2,"y":[42,true]}}""");
        using var reordered = JsonDocument.Parse("""{"data":{"y":[42,true],"x":2},"title":"Workspace"}""");
        using var duplicate = JsonDocument.Parse("""{"title":"Workspace","title":"Other"}""");
        Assert.Equal(ManifestIdentity.Hash(original.RootElement), ManifestIdentity.Hash(reordered.RootElement));
        Assert.Throws<ArgumentException>(() => ManifestIdentity.Hash(duplicate.RootElement));
    }

    [Fact]
    public void ManifestTargetCannotCrossTheTenantOrigin()
    {
        const string root = "https://contoso.sharepoint.com";
        Assert.Equal("/sites/alpha", ManifestIdentity.SharePointSite(root + "/sites/alpha", root).AbsolutePath);
        Assert.Throws<ArgumentException>(() => ManifestIdentity.SharePointSite("https://other.sharepoint.com/sites/alpha", root));
        Assert.Throws<ArgumentException>(() => ManifestIdentity.SharePointSite(root + ":8443/sites/alpha", root));
    }

    [RequiresService("M365_TEST_POSTGRES")]
    public async Task PostgresClaimsOnceAndFencesRecoveredLeases()
    {
        var connectionString = Environment.GetEnvironmentVariable("M365_TEST_POSTGRES");
        var schema = "m365_test_" + Guid.NewGuid().ToString("N");
        await using var connection = new NpgsqlConnection(connectionString);
        await connection.OpenAsync();
        await using (var create = new NpgsqlCommand($"CREATE SCHEMA {schema}", connection))
            await create.ExecuteNonQueryAsync();
        try
        {
            var builder = new NpgsqlConnectionStringBuilder(connectionString) { SearchPath = schema };
            var options = new DbContextOptionsBuilder<OrchestratorDb>().UseNpgsql(builder.ConnectionString).Options;
            await using var first = new OrchestratorDb(options);
            var ct = CancellationToken.None;
            await first.Database.MigrateAsync(ct);
            await first.Database.MigrateAsync(ct);
            var tenant = new Tenant { EntraTenantId = Guid.NewGuid(), TenantName = "Synthetic", ConsentStatus = "active" };
            first.Tenants.Add(tenant);
            var storeFirst = new OrchestratorStore(first);
            var job = storeFirst.Enqueue(tenant.Id, JobTypes.Onboard);
            await first.SaveChangesAsync(ct);
            first.ChangeTracker.Clear();
            await using var second = new OrchestratorDb(options);
            var storeSecond = new OrchestratorStore(second);

            var claims = await Task.WhenAll(storeFirst.ClaimAsync("worker-1", ct), storeSecond.ClaimAsync("worker-2", ct));
            var oldLease = Assert.Single(claims.OfType<Job>());
            Assert.Equal(job.Id, oldLease.Id);
            Assert.Equal(1, oldLease.Attempts);
            Assert.Equal(1, await storeFirst.HeartbeatAsync(oldLease, ct));
            await first.Database.ExecuteSqlInterpolatedAsync($"UPDATE jobs SET lease_expires_at = now() - interval '1 second' WHERE id = {job.Id}", ct);

            var recovered = await storeSecond.ClaimAsync("worker-2", ct);
            Assert.NotNull(recovered);
            Assert.Equal(job.Id, recovered.Id);
            Assert.Equal(2, recovered.Attempts);
            Assert.NotEqual(oldLease.LeaseToken, recovered.LeaseToken);
            Assert.False(await storeFirst.CompleteAsync(oldLease, "succeeded", null, TimeSpan.Zero, null, ct));
            Assert.True(await storeSecond.CompleteAsync(recovered, "succeeded", null, TimeSpan.Zero, new { test = true }, ct));

            var finished = await first.Jobs.AsNoTracking().SingleAsync(ct);
            Assert.Equal("succeeded", finished.Status);
            Assert.Null(finished.LeaseToken);
            Assert.Contains("true", finished.ResultJson!);
            Assert.Equal(3, await first.AuditLogs.CountAsync(ct));
            await Assert.ThrowsAsync<PostgresException>(() => first.Database.ExecuteSqlRawAsync("DELETE FROM audit_logs", ct));
        }
        finally
        {
            await using var drop = new NpgsqlCommand($"DROP SCHEMA {schema} CASCADE", connection);
            await drop.ExecuteNonQueryAsync();
        }
    }

    [RequiresService("M365_TEST_POSTGRES")]
    public async Task RolloutPausesBeforeTheNextRingAndResumesAfterCanaryRecovery()
    {
        var connectionString = Environment.GetEnvironmentVariable("M365_TEST_POSTGRES")!;
        await using var sql = new NpgsqlConnection(connectionString);
        await sql.OpenAsync();
        var schema = "m365_rollout_" + Guid.NewGuid().ToString("N");
        await using (var create = new NpgsqlCommand($"CREATE SCHEMA {schema}", sql))
            await create.ExecuteNonQueryAsync();
        try
        {
            var connection = new NpgsqlConnectionStringBuilder(connectionString) { SearchPath = schema };
            await using var db = new OrchestratorDb(new DbContextOptionsBuilder<OrchestratorDb>()
                .UseNpgsql(connection.ConnectionString).Options);
            await db.Database.MigrateAsync();
            var store = new OrchestratorStore(db);
            var canary = new Tenant { EntraTenantId = Guid.NewGuid(), ConsentStatus = "active" };
            var wave = new Tenant { EntraTenantId = Guid.NewGuid(), ConsentStatus = "active" };
            db.Tenants.AddRange(canary, wave);
            var input = new RolloutJobInput(Guid.NewGuid(), [[canary.Id], [wave.Id], []], 0.1);
            var job = store.Enqueue(canary.Id, JobTypes.Rollout, payload: input);
            await db.SaveChangesAsync();
            db.ChangeTracker.Clear();

            var processor = new JobProcessor(db, store, new WorkloadRegistry([]), null!, null!);
            var c = CancellationToken.None;
            var first = await store.ClaimAsync("rollout-1", c);
            Assert.Equal(job.Id, first?.Id);
            var outcome = await processor.RunAsync(first!, canary, c);
            Assert.Equal("queued", outcome.Status);
            var stage = Assert.IsType<RolloutProgress>(outcome.Value);
            Assert.Equal(0, stage.RingIndex);
            Assert.True(await store.CompleteAsync(first!, outcome.Status, null, outcome.Delay, outcome.Value, c, false));
            Assert.False(await db.Jobs.AnyAsync(j => j.TenantId == wave.Id));

            var canaryJob = await store.ClaimAsync("rollout-2", c);
            Assert.Equal(Assert.Single(stage.Children), canaryJob?.Id);
            Assert.True(await store.CompleteAsync(canaryJob!, "failed_terminal", "Canary failed", TimeSpan.Zero, null, c));
            await db.Database.ExecuteSqlInterpolatedAsync($"UPDATE jobs SET run_after = now() WHERE id = {job.Id}");
            var reporter = await store.ClaimAsync("rollout-1", c);
            Assert.Equal(job.Id, reporter?.Id);
            var paused = await processor.RunAsync(reporter!, canary, c);
            Assert.Equal("failed_terminal", paused.Status);
            Assert.Equal("paused", Assert.IsType<RolloutProgress>(paused.Value).Status);
            Assert.True(await store.CompleteAsync(reporter!, paused.Status, null, paused.Delay, paused.Value, c));
            Assert.False(await db.Jobs.AnyAsync(j => j.TenantId == wave.Id));

            await db.Database.ExecuteSqlInterpolatedAsync($"UPDATE jobs SET status = 'succeeded' WHERE id = {canaryJob!.Id}");
            await db.Database.ExecuteSqlInterpolatedAsync($"UPDATE jobs SET status = 'queued', run_after = now() WHERE id = {job.Id}");
            var resumed = await store.ClaimAsync("rollout-1", c);
            var active = await processor.RunAsync(resumed!, canary, c);
            Assert.Equal(1, Assert.IsType<RolloutProgress>(active.Value).RingIndex);
            Assert.True(await store.CompleteAsync(resumed!, active.Status, null, active.Delay, active.Value, c, false));
            Assert.Equal(1, await db.Jobs.CountAsync(j => j.TenantId == wave.Id && j.JobType == JobTypes.Deploy));
        }
        finally
        {
            await using var drop = new NpgsqlCommand($"DROP SCHEMA {schema} CASCADE", sql);
            await drop.ExecuteNonQueryAsync();
        }
    }

    [RequiresService("M365_TEST_REDIS")]
    public async Task RedisPreventsConcurrentTenantJobsAndUsesLeaseOwnership()
    {
        var connection = Environment.GetEnvironmentVariable("M365_TEST_REDIS");
        using var redis = await ConnectionMultiplexer.ConnectAsync(connection!);
        var locks = new RedisJobLocks(redis);
        var tenant = Guid.NewGuid();
        var job = new Job { LeaseToken = Guid.NewGuid(), WorkspaceManifestId = Guid.NewGuid() };
        var competitor = new Job { LeaseToken = Guid.NewGuid(), WorkspaceManifestId = Guid.NewGuid() };
        var acquired = new List<RedisKey>();
        var second = new List<RedisKey>();
        try
        {
            Assert.True(await locks.AcquireAsync(job, tenant, acquired));
            Assert.Equal(2, acquired.Count);
            Assert.False(await locks.AcquireAsync(competitor, tenant, second));
            await locks.ReleaseAsync(competitor, acquired);
            Assert.True(await locks.RenewAsync(job, acquired));
            await locks.ReleaseAsync(job, acquired);
            Assert.True(await locks.AcquireAsync(competitor, tenant, second));
        }
        finally
        {
            await locks.ReleaseAsync(job, acquired);
            await locks.ReleaseAsync(competitor, second);
        }
    }

}

internal sealed class RequiresServiceAttribute : FactAttribute
{
    public RequiresServiceAttribute(string variable)
    {
        if (string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable(variable)))
            Skip = $"Set {variable} to enable the disposable service test.";
    }
}
