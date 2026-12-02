using System.Net;
using System.Threading.Channels;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.Extensions.Configuration;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Workloads.SharePoint;
using System.Text.Json;
using StackExchange.Redis;

namespace M365Orchestrator.Worker;

internal sealed class JobRunner(IServiceScopeFactory scopes, IConnectionMultiplexer redis, ILogger<JobRunner> logger,
    IDataProtectionProvider protection, IConfiguration configuration)
    : BackgroundService
{
    private readonly string worker = $"{Environment.MachineName}:{Guid.NewGuid():N}";
    private readonly RedisJobLocks locks = new(redis);
    private readonly Channel<byte> wakeup = Channel.CreateBounded<byte>(1);

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        var subscriber = redis.GetSubscriber();
        try
        {
            await subscriber.SubscribeAsync(RedisJobLocks.Wakeup, (_, _) => wakeup.Writer.TryWrite(0));
        }
        catch (RedisException)
        {
            logger.LogWarning("Redis wakeup subscription unavailable. Polling PostgreSQL.");
        }

        while (!stoppingToken.IsCancellationRequested)
        {
            try
            {
                if (await RunNextAsync(stoppingToken))
                    continue;
                using var wait = CancellationTokenSource.CreateLinkedTokenSource(stoppingToken);
                wait.CancelAfter(TimeSpan.FromSeconds(3));
                try { await wakeup.Reader.ReadAsync(wait.Token); }
                catch (OperationCanceledException) when (!stoppingToken.IsCancellationRequested) { }
            }
            catch (OperationCanceledException) when (stoppingToken.IsCancellationRequested)
            {
                break;
            }
            catch (Exception ex)
            {
                logger.LogWarning("Worker loop interrupted by {ErrorType}", ex.GetType().Name);
                await Task.Delay(TimeSpan.FromSeconds(3), stoppingToken);
            }
        }
    }

    private async Task<bool> RunNextAsync(CancellationToken stoppingToken)
    {
        await using var scope = scopes.CreateAsyncScope();
        var db = scope.ServiceProvider.GetRequiredService<OrchestratorDb>();
        var store = scope.ServiceProvider.GetRequiredService<OrchestratorStore>();
        var job = await store.ClaimAsync(worker, stoppingToken);
        if (job is null)
            return false;

        await RuntimeSettings.RestoreAsync(db, protection, configuration, stoppingToken);
        var tenant = await db.Tenants.SingleAsync(t => t.Id == job.TenantId, stoppingToken);
        var acquired = new List<RedisKey>();
        try
        {
            if (!await TryAcquireAsync(job, tenant, acquired))
            {
                await store.CompleteAsync(job, "queued", null, TimeSpan.FromSeconds(4), PreviousResult(job),
                    stoppingToken, countAttempt: false);
                return true;
            }

            using var execution = CancellationTokenSource.CreateLinkedTokenSource(stoppingToken);
            var renewal = RenewAsync(job, acquired, execution);
            try
            {
                var processor = scope.ServiceProvider.GetRequiredService<JobProcessor>();
                var result = await processor.RunAsync(job, tenant, execution.Token);
                await store.CompleteAsync(job, result.Status, null, result.Delay, result.Value,
                    execution.Token, countAttempt: result.Status != "queued");
            }
            catch (Exception ex) when (!execution.IsCancellationRequested)
            {
                db.ChangeTracker.Clear();
                var cause = ex;
                if (ex is PartialApplyException partial)
                {
                    cause = partial.InnerException!;
                    foreach (var change in partial.Changes)
                        store.Audit(job, change.Step, change.Action, change.Target, change.Diff?.GetRawText(), change.RequestId);
                }
                var failure = RetryPolicy.Classify(cause, job.Attempts, job.MaxAttempts);
                var authorizationFailure = RetryPolicy.IsTenantAuthorizationFailure(cause)
                    && job.JobType is not ("NOTIFY_EMAIL" or "NOTIFY_WEBHOOK");
                var error = authorizationFailure ? new TenantAuthorizationException().Message : RetryPolicy.PublicMessage(cause);
                var trackedTenant = await db.Tenants.SingleAsync(t => t.Id == job.TenantId, execution.Token);
                if (authorizationFailure && trackedTenant.ConsentStatus != "suspended")
                {
                    trackedTenant.LastHealthCheckAt = DateTimeOffset.UtcNow;
                    trackedTenant.LastError = error;
                    trackedTenant.ConsentStatus = "auth_error";
                }
                if (job.JobType == JobTypes.Drift && job.WorkspaceManifestId is Guid manifestId)
                {
                    var manifest = await db.Manifests.SingleOrDefaultAsync(m => m.Id == manifestId
                        && m.TenantId == job.TenantId, execution.Token);
                    if (manifest is not null)
                        manifest.LastDriftStatus = "error";
                }
                if (job.JobType == JobTypes.Deploy && failure.Status != "failed_retriable")
                    await RecordDeploymentFailureAsync(db, job, error, execution.Token);
                var retainedResult = ex is PartialApplyException applied
                    ? new { Partial = true, applied.Changes } : PreviousResult(job);
                if (cause is WorkloadHttpException { RequestId: not null } remote)
                    store.Audit(job, "microsoft365_request_failed", "error", requestId: remote.RequestId);
                await store.CompleteAsync(job, failure.Status, error, failure.Delay, retainedResult, execution.Token);
            }
            finally
            {
                await execution.CancelAsync();
                await renewal;
            }
        }
        finally
        {
            try { await locks.ReleaseAsync(job, acquired); }
            catch (RedisException) { logger.LogWarning("Redis lock release failed for job {JobId}", job.Id); }
        }
        return true;
    }

    private static async Task RecordDeploymentFailureAsync(OrchestratorDb db, Job job, string error, CancellationToken ct)
    {
        PackageJobInput? input;
        try { input = JsonSerializer.Deserialize<PackageJobInput>(job.PayloadJson); }
        catch (JsonException) { return; }
        if (input is null)
            return;
        var package = await db.Packages.SingleOrDefaultAsync(p => p.Id == input.PackageId, ct);
        if (package is null)
            return;
        var deployment = await db.Deployments.SingleOrDefaultAsync(d => d.TenantId == job.TenantId
            && d.SolutionId == package.SolutionId, ct);
        if (deployment?.Status == "deployed")
            return;
        if (deployment is null)
        {
            deployment = new() { TenantId = job.TenantId, SolutionId = package.SolutionId };
            db.Deployments.Add(deployment);
        }
        deployment.PackageId = package.Id;
        deployment.Status = "failed";
        deployment.ErrorDetail = error;
        deployment.UpdatedAt = DateTimeOffset.UtcNow;
    }

    private static object? PreviousResult(Job job) => job.ResultJson is null
        ? null : JsonSerializer.Deserialize<JsonElement>(job.ResultJson);

    private async Task<bool> TryAcquireAsync(Job job, Tenant tenant, List<RedisKey> acquired)
    {
        try { return await locks.AcquireAsync(job, tenant.EntraTenantId, acquired); }
        catch (Exception ex) when (ex is RedisException or TimeoutException)
        {
            logger.LogWarning("Redis lock acquisition unavailable for job {JobId}", job.Id);
            return false;
        }
    }

    private async Task RenewAsync(Job job, List<RedisKey> acquired, CancellationTokenSource execution)
    {
        using var timer = new PeriodicTimer(TimeSpan.FromSeconds(25));
        try
        {
            while (await timer.WaitForNextTickAsync(execution.Token))
            {
                await using var scope = scopes.CreateAsyncScope();
                var store = scope.ServiceProvider.GetRequiredService<OrchestratorStore>();
                if (!await locks.RenewAsync(job, acquired) || await store.HeartbeatAsync(job, execution.Token) != 1)
                {
                    execution.Cancel();
                    return;
                }
            }
        }
        catch (OperationCanceledException) when (execution.IsCancellationRequested) { }
        catch (Exception ex)
        {
            logger.LogWarning("Lease heartbeat failed for job {JobId} ({ErrorType})", job.Id, ex.GetType().Name);
            execution.Cancel();
        }
    }
}

public static class RetryPolicy
{
    public static bool IsTenantAuthorizationFailure(Exception error) => error is TenantAuthorizationException
        || error is WorkloadHttpException { StatusCode: HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden };

    public static (string Status, TimeSpan Delay) Classify(Exception error, int attempts, int maxAttempts)
    {
        var transient = error is TimeoutException or TaskCanceledException or RedisException
            || error is IOException
            or Npgsql.NpgsqlException { IsTransient: true }
            || error is HttpRequestException request && (request.StatusCode is null or HttpStatusCode.TooManyRequests
                or HttpStatusCode.RequestTimeout || (int)request.StatusCode >= 500);
        if (!transient)
            return ("failed_terminal", TimeSpan.Zero);
        if (attempts >= maxAttempts)
            return ("dead_letter", TimeSpan.Zero);
        var delay = TimeSpan.FromSeconds(Math.Min(300, Math.Pow(2, attempts)) + Random.Shared.NextDouble());
        if (error is WorkloadHttpException { RetryAfter: { } retryAfter } && retryAfter > delay)
            delay = retryAfter;
        return ("failed_retriable", delay);
    }

    public static string PublicMessage(Exception error) => error switch
    {
        WorkloadHttpException request => request.Message,
        HttpRequestException request when request.StatusCode is { } status => $"Microsoft 365 returned HTTP {(int)status}.",
        ArgumentException invalid => invalid.Message,
        InvalidDataException invalid => invalid.Message,
        _ => $"Operation failed ({error.GetType().Name})."
    };
}
