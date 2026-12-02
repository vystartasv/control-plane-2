using M365Orchestrator.Domain;
using StackExchange.Redis;

namespace M365Orchestrator.Infrastructure;

public sealed class RedisJobLocks(IConnectionMultiplexer redis)
{
    public static RedisChannel Wakeup { get; } = RedisChannel.Literal("m365:channel:jobs:new");
    private static readonly TimeSpan Ttl = TimeSpan.FromMinutes(2);
    private readonly IDatabase db = redis.GetDatabase();

    public async Task<bool> AcquireAsync(Job job, Guid entraTenantId, ICollection<RedisKey> acquired)
    {
        foreach (var key in Keys(job, entraTenantId))
        {
            if (!await db.LockTakeAsync(key, job.LeaseToken!.Value.ToString("N"), Ttl))
                return false;
            acquired.Add(key);
        }
        return true;
    }

    public async Task<bool> RenewAsync(Job job, IEnumerable<RedisKey> acquired)
    {
        foreach (var key in acquired)
            if (!await db.LockExtendAsync(key, job.LeaseToken!.Value.ToString("N"), Ttl))
                return false;
        return true;
    }

    public async Task ReleaseAsync(Job job, IEnumerable<RedisKey> acquired)
    {
        foreach (var key in acquired.Reverse())
            await db.LockReleaseAsync(key, job.LeaseToken!.Value.ToString("N"));
    }

    private static IEnumerable<RedisKey> Keys(Job job, Guid tenant)
    {
        // A rollout coordinates child jobs and never calls SharePoint directly.
        if (job.JobType == JobTypes.Rollout)
            yield break;
        yield return $"m365:lock:tenant:{tenant:D}";
        if (job.WorkspaceManifestId is Guid manifestId)
            yield return $"m365:lock:resource:{manifestId:D}";
    }
}
