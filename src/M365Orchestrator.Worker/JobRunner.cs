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
using System.Net.Mail;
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
        await RuntimeSettings.RestoreAsync(db, protection, configuration, stoppingToken);
        await QueueExpiredLeaseNoticesAsync(db, store, stoppingToken);
        if (job is null)
            return false;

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
                var completed = await store.CompleteAsync(job, failure.Status, error, failure.Delay, retainedResult, execution.Token);
                if (completed)
                {
                    try { await QueueOperationalNoticesAsync(db, store, tenant, job, failure.Status, error, execution.Token); }
                    catch (Exception noticeError) when (noticeError is not OperationCanceledException)
                    {
                        logger.LogWarning("Could not queue an operational notice for job {JobId} ({ErrorType})",
                            job.Id, noticeError.GetType().Name);
                    }
                }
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

    private async Task QueueOperationalNoticesAsync(OrchestratorDb db, OrchestratorStore store, Tenant tenant,
        Job sourceJob, string status, string error, CancellationToken ct)
    {
        await using var tx = await db.Database.BeginTransactionAsync(ct);
        var lockedJob = await db.Jobs.FromSqlInterpolated($"SELECT * FROM jobs WHERE id = {sourceJob.Id} FOR UPDATE")
            .SingleOrDefaultAsync(ct);
        if (lockedJob is null || await db.AuditLogs.AnyAsync(a => a.JobId == lockedJob.Id
                && a.Step == "operational_notification", ct))
        {
            await tx.CommitAsync(ct);
            return;
        }

        var notices = OperationalNotifications.Build(tenant, lockedJob, status, error, configuration);
        if (notices.Count == 0)
        {
            store.Audit(lockedJob, "operational_notification", "skipped",
                diff: JsonSerializer.Serialize(new { reason = "No configured allowed destination." }));
            await db.SaveChangesAsync(ct);
            await tx.CommitAsync(ct);
            return;
        }
        foreach (var notice in notices)
        {
            store.Enqueue(tenant.Id, notice.JobType, sourceJob.WorkspaceManifestId,
                payload: notice.Payload, workloadType: sourceJob.WorkloadType);
            store.Audit(lockedJob, "operational_notification", "queue", target: notice.JobType,
                diff: JsonSerializer.Serialize(new { sourceJobId = sourceJob.Id, status }));
        }
        await db.SaveChangesAsync(ct);
        await tx.CommitAsync(ct);
        try { await redis.GetSubscriber().PublishAsync(RedisJobLocks.Wakeup, "queued"); }
        catch (RedisException) { logger.LogWarning("Redis wakeup unavailable after queuing an operational notice"); }
    }

    private async Task QueueExpiredLeaseNoticesAsync(OrchestratorDb db, OrchestratorStore store, CancellationToken ct)
    {
        var jobIds = await db.AuditLogs.AsNoTracking().Where(a => a.Step == "dead_letter" && a.Action == "error"
                && a.JobId != null && !db.AuditLogs.Any(mark => mark.JobId == a.JobId
                    && mark.Step == "operational_notification"))
            .Select(a => a.JobId!.Value).Distinct().Take(20).ToListAsync(ct);
        if (jobIds.Count == 0) return;

        foreach (var id in jobIds)
        {
            var source = await db.Jobs.AsNoTracking().SingleOrDefaultAsync(j => j.Id == id
                && j.Status == "dead_letter", ct);
            if (source is null) continue;
            var tenant = await db.Tenants.AsNoTracking().SingleOrDefaultAsync(t => t.Id == source.TenantId, ct);
            if (tenant is null) continue;
            await QueueOperationalNoticesAsync(db, store, tenant, source, source.Status,
                source.LastError ?? "Worker lease expired.", ct);
        }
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

internal static class OperationalNotifications
{
    public static IReadOnlyList<OperationalNotice> Build(Tenant tenant, Job sourceJob, string status,
        string error, IConfiguration configuration)
    {
        if (sourceJob.JobType is "NOTIFY_EMAIL" or "NOTIFY_WEBHOOK"
            || status is not ("failed_terminal" or "dead_letter"))
            return [];

        var tenantName = string.IsNullOrWhiteSpace(tenant.TenantName) ? tenant.EntraTenantId.ToString("D") : tenant.TenantName;
        var adminUrl = AdminUrl(configuration["Entra:PublicOrigin"]);
        var errorSummary = error.Length <= 600 ? error : error[..600];
        var notices = new List<OperationalNotice>();
        var settings = configuration.GetSection("Notifications");
        var recipients = AllowedApprovers(tenant.DefaultApproversJson,
            settings.GetSection("AllowedEmailRecipients").Get<string[]>() ?? []);
        var webhookUrl = settings["ApproverWebhookUrl"];
        var allowedWebhooks = settings.GetSection("AllowedWebhookUrls").Get<string[]>() ?? [];
        if (IsAllowedWebhook(webhookUrl, allowedWebhooks))
        {
            notices.Add(new("NOTIFY_WEBHOOK", new OperationalWebhookPayload(webhookUrl!,
                sourceJob.JobType == JobTypes.Onboard ? "health_check_error" : "job_failed",
                sourceJob.Id, string.Empty, sourceJob.JobType, recipients, tenant.Id, tenant.EntraTenantId,
                tenantName, status, errorSummary, adminUrl)));
        }

        var smtpPort = settings.GetValue<int>("SmtpPort");
        if (recipients.Length > 0 && !string.IsNullOrWhiteSpace(settings["SmtpHost"])
            && smtpPort is >= 1 and <= 65535 && !string.IsNullOrWhiteSpace(settings["SmtpUsername"])
            && !string.IsNullOrWhiteSpace(settings["SmtpPassword"]) && ValidEmail(settings["FromAddress"]))
        {
            var body = $"An M365 Orchestrator job failed.\n\nTenant: {tenantName} (Entra {tenant.EntraTenantId:D}; record {tenant.Id:D})\n"
                + $"Source job: {sourceJob.Id:D} ({sourceJob.JobType})\nStatus: {status}\nError: {errorSummary}\n"
                + $"Open jobs: {adminUrl}";
            notices.Add(new("NOTIFY_EMAIL", new OperationalEmailPayload(recipients,
                "M365 Orchestrator operational failure", body)));
        }
        return notices;
    }

    private static bool IsAllowedWebhook(string? value, string[] allowed) =>
        Uri.TryCreate(value, UriKind.Absolute, out var uri) && uri.Scheme == Uri.UriSchemeHttps
        && uri.UserInfo.Length == 0 && uri.Fragment.Length == 0
        && allowed.Contains(value, StringComparer.Ordinal);

    private static string[] AllowedApprovers(string json, string[] allowed)
    {
        string[] recipients;
        try { recipients = JsonSerializer.Deserialize<string[]>(json) ?? []; }
        catch (JsonException) { return []; }
        return recipients.Length > 0 && recipients.All(address => ValidEmail(address)
            && allowed.Contains(address, StringComparer.OrdinalIgnoreCase)) ? recipients.Distinct(StringComparer.OrdinalIgnoreCase).ToArray() : [];
    }

    private static bool ValidEmail(string? value)
    {
        if (string.IsNullOrWhiteSpace(value) || value.Length > 254 || value.Any(char.IsWhiteSpace)) return false;
        try
        {
            var address = new MailAddress(value);
            return string.Equals(address.Address, value, StringComparison.OrdinalIgnoreCase);
        }
        catch (FormatException) { return false; }
    }

    private static string AdminUrl(string? publicOrigin)
    {
        if (Uri.TryCreate(publicOrigin, UriKind.Absolute, out var origin)
            && (origin.Scheme == Uri.UriSchemeHttps || origin.IsLoopback && origin.Scheme == Uri.UriSchemeHttp)
            && origin.UserInfo.Length == 0)
            return new Uri(origin, "/admin#jobs").AbsoluteUri;
        return "/admin#jobs";
    }
}

internal sealed record OperationalNotice(string JobType, object Payload);
internal sealed record OperationalWebhookPayload(string Url, string Event, Guid SourceJobId, string SiteUrl,
    string SourceJobType, string[]? Recipients, Guid TenantId, Guid EntraTenantId, string TenantName, string Status,
    string Error, string AdminUrl);
internal sealed record OperationalEmailPayload(string[] Recipients, string Subject, string Body);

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
