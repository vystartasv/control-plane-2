using System.Text.Json;

namespace M365Orchestrator.Domain;

public interface IM365WorkloadProvider
{
    string WorkloadType { get; }
    IReadOnlyList<string> RequiredPermissions { get; }
    Task<ValidationResult> ValidateManifestAsync(JsonElement spec, CancellationToken ct);
    ManifestTarget GetManifestTarget(TenantContext tenant, JsonElement validatedSpec);
    string NormalizeCaptureTarget(TenantContext tenant, string targetResourceUri);
    Task<PlanResult> PlanAsync(TenantContext tenant, WorkspaceManifest manifest, CancellationToken ct);
    Task<ApplyResult> ApplyAsync(TenantContext tenant, WorkspaceManifest manifest, CancellationToken ct);
    Task<JsonElement> CaptureStateAsync(TenantContext tenant, string targetResourceUri, CancellationToken ct);
    Task<bool> SiteAliasExistsAsync(TenantContext tenant, string alias, CancellationToken ct);
}

public interface IEntraTokens
{
    Task<string> GetAsync(Guid tenantId, string resource, CancellationToken ct);
    Task<string> GetForSlotAsync(Guid tenantId, string resource, string slot, CancellationToken ct) =>
        GetAsync(tenantId, resource, ct);
}

public sealed record TenantContext(Guid Id, Guid EntraTenantId, string SpoRootUrl, string SpoAdminUrl,
    string? AppCatalogUrl = null);
public sealed record ValidationResult(IReadOnlyList<string> Errors)
{
    public bool IsValid => Errors.Count == 0;
}

public sealed record ManifestTarget(string ResourceUri, string Alias);
public sealed record PlanResult(IReadOnlyList<Change> Changes, bool InspectionComplete = true);
public sealed record ApplyResult(IReadOnlyList<Change> Changes, bool InspectionComplete = true);
public sealed record OwnerHealthResult(int ActiveOwnerCount, IReadOnlyList<string> InactiveOwners);
public sealed record Change(string Step, string Action, string Target, JsonElement? Diff = null, string? RequestId = null);

public sealed class WorkloadRegistry(IEnumerable<IM365WorkloadProvider> providers)
{
    private readonly Dictionary<string, IM365WorkloadProvider> workloads =
        providers.ToDictionary(provider => provider.WorkloadType, StringComparer.Ordinal);

    public IReadOnlyCollection<IM365WorkloadProvider> All => workloads.Values;

    public IM365WorkloadProvider Get(string type) => workloads.TryGetValue(type, out var provider)
        ? provider
        : throw new ArgumentException("Unsupported workload.");
}

public sealed class WorkloadHttpException(string message, System.Net.HttpStatusCode statusCode,
    TimeSpan? retryAfter = null, string? requestId = null) : HttpRequestException(message, null, statusCode)
{
    public TimeSpan? RetryAfter { get; } = retryAfter;
    public string? RequestId { get; } = requestId;
}

public sealed class TenantAuthorizationException() : Exception("Microsoft 365 authorization failed. Restore the required application permissions and consent, then retry onboarding.");

public static class JobTypes
{
    public const string Onboard = "ONBOARD_TENANT";
    public const string Deploy = "DEPLOY_PACKAGE";
    public const string Reconcile = "RECONCILE_WORKSPACE";
    public const string Drift = "DRIFT_SCAN";
    public const string Rollout = "ROLLOUT_RING";
    public const string Capture = "CAPTURE_TEMPLATE";
}
