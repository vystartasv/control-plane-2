using System.Text.Json;
using System.Text.Json.Nodes;
using System.Net.Mail;
using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.Configuration;
using M365Orchestrator.Domain;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Workloads.SharePoint.TenantOperations;

namespace M365Orchestrator.Worker;

internal sealed class JobProcessor(OrchestratorDb db, OrchestratorStore store, WorkloadRegistry workloads,
    SharePointTenantOperations sharePoint, IConfiguration configuration)
{
    private static readonly string[] Rings = ["canary", "wave_1", "all"];

    public async Task<JobOutcome> RunAsync(Job job, Tenant tenant, CancellationToken ct)
    {
        var isNotification = job.JobType is "NOTIFY_EMAIL" or "NOTIFY_WEBHOOK";
        if (!isNotification && (tenant.ConsentStatus == "suspended" || (tenant.ConsentStatus != "active"
            && job.JobType is not (JobTypes.Onboard or JobTypes.Rollout))))
            throw new ArgumentException("The tenant connection is inactive.");

        return job.JobType switch
        {
            JobTypes.Onboard => await OnboardAsync(job, tenant, ct),
            JobTypes.Deploy => await DeployAsync(job, tenant, ct),
            JobTypes.Reconcile or JobTypes.Drift => await ReconcileAsync(job, tenant, ct),
            JobTypes.Capture => await CaptureAsync(job, tenant, ct),
            JobTypes.Rollout => await RolloutAsync(job, ct),
            "NOTIFY_WEBHOOK" => await NotifyAsync(job, ct),
            "NOTIFY_EMAIL" => await NotifyEmailAsync(job, ct),
            _ => throw new ArgumentException("Unsupported job type.")
        };
    }

    private async Task<JobOutcome> CaptureAsync(Job job, Tenant tenant, CancellationToken ct)
    {
        var url = Parse<CaptureJobInput>(job.PayloadJson).SiteUrl;
        var result = await workloads.Get(job.WorkloadType).CaptureStateAsync(tenant.ToContext(), url, ct);
        store.Audit(job, "capture_template", "create", url);
        return JobOutcome.Success(result);
    }

    private async Task<JobOutcome> OnboardAsync(Job job, Tenant tenant, CancellationToken ct)
    {
        var metadata = JsonNode.Parse(tenant.MetadataJson);
        var result = await sharePoint.OnboardAsync(tenant.EntraTenantId,
            metadata?["spoAdminUrlOverride"]?.GetValue<string>(), ct);
        tenant.TenantName = result.TenantName;
        tenant.DefaultDomain = result.DefaultDomain;
        tenant.SpoRootUrl = result.SpoRootUrl;
        tenant.SpoAdminUrl = result.SpoAdminUrl;
        tenant.AppCatalogUrl = result.AppCatalogUrl;
        tenant.GrantedScopesJson = JsonSerializer.Serialize(result.GrantedScopes);
        tenant.DiscoveredThemesJson = result.DiscoveredThemes.GetRawText();
        tenant.LastHealthCheckAt = DateTimeOffset.UtcNow;
        tenant.UpdatedAt = DateTimeOffset.UtcNow;
        tenant.LastError = null;
        tenant.ConsentStatus = "active";
        store.Audit(job, "onboard_tenant", "update", tenant.SpoRootUrl);
        return JobOutcome.Success();
    }

    private async Task<JobOutcome> DeployAsync(Job job, Tenant tenant, CancellationToken ct)
    {
        var id = Parse<PackageJobInput>(job.PayloadJson).PackageId;
        var package = await db.Packages.SingleOrDefaultAsync(p => p.Id == id && p.WorkloadType == job.WorkloadType, ct)
            ?? throw new ArgumentException("Package no longer exists.");
        var deployment = await db.Deployments.SingleOrDefaultAsync(d =>
            d.TenantId == tenant.Id && d.SolutionId == package.SolutionId, ct);
        if (deployment is not null && deployment.Status == "deployed"
            && Version.Parse(deployment.DeployedVersion) > Version.Parse(package.Version))
            throw new ArgumentException("A newer package version is already deployed.");

        if (deployment is null)
        {
            deployment = new() { TenantId = tenant.Id, SolutionId = package.SolutionId, PackageId = package.Id };
            db.Deployments.Add(deployment);
        }

        var artifact = new PackageArtifact(package.SolutionId, package.Name, package.Version, package.Sha256,
            package.StoragePath, package.SkipFeatureDeployment, Parse<PackagePermission[]>(package.PermissionRequestsJson),
            package.RequiresApproval);
        var approved = package.ApprovedAt is not null;
        var change = package.RequiresApproval && !approved
            ? new Change("package_permissions", "skip", package.SolutionId.ToString("D"))
            : await sharePoint.DeployAsync(tenant.ToContext(), artifact, approved, ct);
        if (change.Action == "skip")
        {
            package.RequiresApproval = true;
            if (deployment.Status != "deployed")
                deployment.Status = "awaiting_approval";
            Audit(job, [change]);
            return new("failed_terminal", TimeSpan.Zero, new { Status = "awaiting_approval", Changes = new[] { change } });
        }

        deployment.PackageId = package.Id;
        deployment.DeployedVersion = package.Version;
        deployment.Status = "deployed";
        deployment.ErrorDetail = null;
        deployment.UpdatedAt = DateTimeOffset.UtcNow;
        Audit(job, [change]);
        return JobOutcome.Success(new[] { change });
    }

    private async Task<JobOutcome> ReconcileAsync(Job job, Tenant tenant, CancellationToken ct)
    {
        var manifest = await db.Manifests.SingleOrDefaultAsync(m => m.Id == job.WorkspaceManifestId
            && m.TenantId == tenant.Id && m.WorkloadType == job.WorkloadType, ct)
            ?? throw new ArgumentException("Workspace manifest no longer exists.");
        var desiredHash = Parse<ManifestJobInput>(job.PayloadJson).DesiredHash;
        if (manifest.DesiredHash != desiredHash)
        {
            store.Audit(job, "manifest_revision", "skip", manifest.TargetResourceUri);
            return JobOutcome.Success(new { Status = "superseded" });
        }

        var provider = workloads.Get(job.WorkloadType);
        using var document = JsonDocument.Parse(manifest.ManifestJson);
        var validation = await provider.ValidateManifestAsync(document.RootElement, ct);
        if (!validation.IsValid)
            throw new ArgumentException(string.Join(" ", validation.Errors));

        IReadOnlyList<Change> changes;
        if (job.Mode == "plan")
        {
            var plan = await provider.PlanAsync(tenant.ToContext(), manifest, ct);
            changes = plan.Changes;
            if (job.JobType == JobTypes.Drift)
            {
                var drifted = changes.Any(c => c.Action is not ("noop" or "skip"));
                manifest.LastDriftStatus = drifted ? "drifted" : plan.InspectionComplete ? "in_sync" : "unknown";
                if (drifted)
                {
                    EnqueueNotification(job, manifest, document.RootElement, "notifyOnDrift", "drift");
                    if (configuration.GetValue<bool>("Scheduler:AutoRemediate") && manifest.ApprovalStatus == "approved")
                        store.Enqueue(job.TenantId, JobTypes.Reconcile, manifest.Id,
                            payload: new ManifestJobInput(manifest.DesiredHash), workloadType: manifest.WorkloadType);
                }
            }
        }
        else
        {
            if (manifest.ApprovalStatus != "approved")
                throw new ArgumentException("This manifest revision requires approval.");
            var result = await provider.ApplyAsync(tenant.ToContext(), manifest, ct);
            changes = result.Changes;
            if (!result.InspectionComplete)
            {
                manifest.LastDriftStatus = "unknown";
                Audit(job, changes);
                return JobOutcome.Success(new { Status = "inspection_skipped", Changes = changes });
            }
            manifest.AppliedHash = manifest.DesiredHash;
            manifest.LastDriftStatus = "in_sync";
            manifest.LastReconciledAt = DateTimeOffset.UtcNow;
            EnqueueNotification(job, manifest, document.RootElement, "notifyOnComplete", "completed");
        }
        Audit(job, changes);
        return JobOutcome.Success(new { Changes = changes });
    }

    private async Task<JobOutcome> RolloutAsync(Job job, CancellationToken ct)
    {
        var input = Parse<RolloutJobInput>(job.PayloadJson);
        var stage = job.ResultJson is null ? new RolloutProgress(0, [], "queued")
            : Parse<RolloutProgress>(job.ResultJson);
        if (stage.Children.Length > 0)
        {
            var children = await db.Jobs.Where(j => stage.Children.Contains(j.Id)).Select(j => j.Status).ToListAsync(ct);
            if (children.Count != stage.Children.Length)
                return new("failed_terminal", TimeSpan.Zero, stage with { Status = "paused" });
            if (children.Any(s => s is "queued" or "running" or "failed_retriable"))
                return JobOutcome.Defer(stage);
            var rate = (double)children.Count(s => s != "succeeded") / children.Count;
            store.Audit(job, $"rollout_{Rings[stage.RingIndex]}", rate > input.FailureThreshold ? "error" : "update",
                diff: JsonSerializer.Serialize(new { FailureRate = rate }));
            if (rate > input.FailureThreshold)
                return new("failed_terminal", TimeSpan.Zero, stage with { Status = "paused", FailureRate = rate });
            stage = new(stage.RingIndex + 1, [], "queued", rate);
        }

        while (stage.RingIndex < Rings.Length && input.TenantIds[stage.RingIndex].Length == 0)
            stage = stage with { RingIndex = stage.RingIndex + 1 };
        if (stage.RingIndex == Rings.Length)
            return JobOutcome.Success(stage with { Status = "completed" });
        var ids = input.TenantIds[stage.RingIndex].Select(tenantId =>
            store.Enqueue(tenantId, JobTypes.Deploy, payload: new PackageJobInput(input.PackageId)).Id).ToArray();
        store.Audit(job, $"rollout_{Rings[stage.RingIndex]}", "create",
            diff: JsonSerializer.Serialize(new { Deployments = ids.Length }));
        return JobOutcome.Defer(new(stage.RingIndex, ids, "running"));
    }

    private void EnqueueNotification(Job job, WorkspaceManifest manifest, JsonElement spec, string flag, string @event)
    {
        if (spec.TryGetProperty("notifications", out var options)
            && options.TryGetProperty(flag, out var enabled) && enabled.ValueKind == JsonValueKind.True
            && options.TryGetProperty("webhookUrl", out var url) && url.ValueKind == JsonValueKind.String)
            store.Enqueue(job.TenantId, "NOTIFY_WEBHOOK", manifest.Id,
                payload: new WebhookInput(url.GetString()!, @event, job.Id, manifest.TargetResourceUri));
    }

    private async Task<JobOutcome> NotifyAsync(Job job, CancellationToken ct)
    {
        var input = Parse<WebhookInput>(job.PayloadJson);
        if (!Uri.TryCreate(input.Url, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps
            || uri.UserInfo.Length != 0 || uri.Fragment.Length != 0
            || configuration.GetSection("Notifications:AllowedWebhookUrls").Get<string[]>()?.Contains(
                input.Url, StringComparer.Ordinal) != true)
            throw new ArgumentException("Webhook URL is outside the operator allowlist.");
        using var handler = new SocketsHttpHandler { AllowAutoRedirect = false };
        using var http = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(15) };
        using var request = new HttpRequestMessage(HttpMethod.Post, uri)
        {
            Content = System.Net.Http.Json.JsonContent.Create(new
            {
                input.Event, input.SourceJobId, input.SiteUrl, TenantId = input.TenantId ?? job.TenantId,
                input.EntraTenantId,
                input.SourceJobType, input.TenantName, input.Status, input.Error, input.AdminUrl, job.WorkspaceManifestId,
                input.Recipients
            })
        };
        request.Headers.TryAddWithoutValidation("Idempotency-Key", job.Id.ToString("D"));
        using var response = await http.SendAsync(request, ct);
        if (!response.IsSuccessStatusCode)
            throw new WorkloadHttpException("Webhook delivery failed.", response.StatusCode,
                response.Headers.RetryAfter?.Delta ?? response.Headers.RetryAfter?.Date - DateTimeOffset.UtcNow);
        return JobOutcome.Success();
    }

    private async Task<JobOutcome> NotifyEmailAsync(Job job, CancellationToken ct)
    {
        var input = Parse<EmailInput>(job.PayloadJson);
        var settings = configuration.GetSection("Notifications");
        var host = settings["SmtpHost"];
        var port = settings.GetValue<int>("SmtpPort");
        var username = settings["SmtpUsername"];
        var password = settings["SmtpPassword"];
        var from = settings["FromAddress"];
        var allowedRecipients = settings.GetSection("AllowedEmailRecipients").Get<string[]>() ?? [];
        if (string.IsNullOrWhiteSpace(host) || port is < 1 or > 65535
            || string.IsNullOrWhiteSpace(username) || string.IsNullOrWhiteSpace(password)
            || !TryEmailAddress(from, out var sender) || allowedRecipients.Length == 0)
            throw new InvalidOperationException("SMTP notifications are not configured safely.");

        var recipients = input.Recipients?.Distinct(StringComparer.OrdinalIgnoreCase).ToArray() ?? [];
        if (recipients.Length == 0 || recipients.Any(address => !TryEmailAddress(address, out _)
                || !allowedRecipients.Contains(address, StringComparer.OrdinalIgnoreCase)))
            throw new ArgumentException("Email recipients must be valid addresses in the operator allowlist.");
        if (string.IsNullOrWhiteSpace(input.Subject) || input.Subject.Length > 998
            || input.Body is null || input.Body.Length > 100_000)
            throw new ArgumentException("Email subject or body is invalid.");

        using var message = new MailMessage { From = sender!, Subject = input.Subject, Body = input.Body };
        foreach (var address in recipients)
            message.To.Add(new MailAddress(address));
        using var client = new SmtpClient(host, port)
        {
            EnableSsl = settings.GetValue<bool>("EnableSsl"),
            Credentials = new System.Net.NetworkCredential(username, password)
        };
        await client.SendMailAsync(message, ct);
        return JobOutcome.Success();
    }

    private static bool TryEmailAddress(string? value, out MailAddress? address)
    {
        address = null;
        if (string.IsNullOrWhiteSpace(value) || value.Length > 254 || value.Any(char.IsWhiteSpace))
            return false;
        try
        {
            var parsed = new MailAddress(value);
            if (!string.Equals(parsed.Address, value, StringComparison.OrdinalIgnoreCase))
                return false;
            address = parsed;
            return true;
        }
        catch (FormatException) { return false; }
    }

    private void Audit(Job job, IEnumerable<Change> changes)
    {
        foreach (var change in changes)
            store.Audit(job, change.Step, change.Action, change.Target, change.Diff?.GetRawText(), change.RequestId);
    }

    private static T Parse<T>(string json) => JsonSerializer.Deserialize<T>(json)
        ?? throw new ArgumentException("Invalid job payload.");

    private sealed record WebhookInput(string Url, string Event, Guid SourceJobId, string SiteUrl,
        string[]? Recipients = null, Guid? TenantId = null, Guid? EntraTenantId = null, string? SourceJobType = null,
        string? TenantName = null, string? Status = null, string? Error = null, string? AdminUrl = null);
    private sealed record EmailInput(string[]? Recipients, string Subject, string Body);
}

internal sealed record JobOutcome(string Status, TimeSpan Delay, object? Value)
{
    public static JobOutcome Success(object? value = null) => new("succeeded", TimeSpan.Zero, value);
    public static JobOutcome Defer(RolloutProgress progress) => new("queued", TimeSpan.FromSeconds(10), progress);
}
