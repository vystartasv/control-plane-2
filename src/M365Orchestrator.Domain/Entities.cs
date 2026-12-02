namespace M365Orchestrator.Domain;

public sealed class Tenant
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public Guid EntraTenantId { get; set; }
    public string TenantName { get; set; } = "";
    public string DefaultDomain { get; set; } = "";
    public string SpoRootUrl { get; set; } = "";
    public string SpoAdminUrl { get; set; } = "";
    public string? AppCatalogUrl { get; set; }
    public string ConsentStatus { get; set; } = "pending_consent";
    public string GrantedScopesJson { get; set; } = "[]";
    public string DiscoveredThemesJson { get; set; } = "[]";
    public string DiscoveredLabelsJson { get; set; } = "[]";
    public string DefaultApproversJson { get; set; } = "[]";
    public bool IsDemoTenant { get; set; }
    public DateTimeOffset? ExpiresAt { get; set; }
    public DateTimeOffset? LastConsentAt { get; set; }
    public DateTimeOffset? LastHealthCheckAt { get; set; }
    public string? LastError { get; set; }
    public string MetadataJson { get; set; } = "{}";
    public DateTimeOffset CreatedAt { get; set; } = DateTimeOffset.UtcNow;
    public DateTimeOffset UpdatedAt { get; set; } = DateTimeOffset.UtcNow;

    public TenantContext ToContext() => new(Id, EntraTenantId, SpoRootUrl, SpoAdminUrl, AppCatalogUrl);
}

public sealed class Package
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public string WorkloadType { get; set; } = "sharepoint";
    public string Name { get; set; } = "";
    public Guid SolutionId { get; set; }
    public string Version { get; set; } = "";
    public string Sha256 { get; set; } = "";

    public string StoragePath { get; set; } = "";
    public bool SkipFeatureDeployment { get; set; } = true;
    public string PermissionRequestsJson { get; set; } = "[]";
    public bool RequiresApproval { get; set; }
    public DateTimeOffset? ApprovedAt { get; set; }
    public string? ApprovedBy { get; set; }
    public DateTimeOffset CreatedAt { get; set; } = DateTimeOffset.UtcNow;
}

public sealed class TenantPackageDeployment
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public Guid TenantId { get; set; }
    public Guid PackageId { get; set; }
    public Guid SolutionId { get; set; }
    public string DeployedVersion { get; set; } = "";
    public string Status { get; set; } = "pending";
    public string? ErrorDetail { get; set; }
    public DateTimeOffset UpdatedAt { get; set; } = DateTimeOffset.UtcNow;
}

public sealed class WorkspaceManifest
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public Guid TenantId { get; set; }
    public string WorkloadType { get; set; } = "sharepoint";
    public string TargetResourceUri { get; set; } = "";
    public string ResourceAlias { get; set; } = "";
    public Guid? TemplateId { get; set; }
    public string? RequestedBy { get; set; }
    public string Ring { get; set; } = "wave_1";
    public string ApprovalStatus { get; set; } = "draft";
    public string? ApprovedBy { get; set; }
    public string LifecycleState { get; set; } = "active";
    public DateTimeOffset? ReviewDueAt { get; set; }
    public string AttestationStatus { get; set; } = "valid";
    public DateTimeOffset? LastAttestedAt { get; set; }
    public string ManagedOwnersJson { get; set; } = "[]";
    public string ManifestJson { get; set; } = "{}";
    public string DesiredHash { get; set; } = "";
    public string? AppliedHash { get; set; }
    public string LastDriftStatus { get; set; } = "unknown";
    public DateTimeOffset? LastReconciledAt { get; set; }
    public DateTimeOffset CreatedAt { get; set; } = DateTimeOffset.UtcNow;
    public DateTimeOffset UpdatedAt { get; set; } = DateTimeOffset.UtcNow;
}

public sealed class Job
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public Guid TenantId { get; set; }
    public Guid? WorkspaceManifestId { get; set; }
    public string WorkloadType { get; set; } = "sharepoint";
    public string JobType { get; set; } = "";
    public string Mode { get; set; } = "apply";
    public string PayloadJson { get; set; } = "{}";
    public string Status { get; set; } = "queued";
    public int Attempts { get; set; }
    public int MaxAttempts { get; set; } = 6;
    public DateTimeOffset RunAfter { get; set; } = DateTimeOffset.UtcNow;
    public string? LockedBy { get; set; }
    public DateTimeOffset? LeaseExpiresAt { get; set; }
    public string? LastError { get; set; }
    public DateTimeOffset CreatedAt { get; set; } = DateTimeOffset.UtcNow;
    public DateTimeOffset UpdatedAt { get; set; } = DateTimeOffset.UtcNow;
    public Guid? LeaseToken { get; set; }
    public string? ResultJson { get; set; }
}

public sealed class AuditLog
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public Guid? JobId { get; set; }
    public Guid TenantId { get; set; }
    public Guid? WorkspaceManifestId { get; set; }
    public string WorkloadType { get; set; } = "sharepoint";
    public string ActorType { get; set; } = "";
    public string? ActorId { get; set; }
    public string Step { get; set; } = "";
    public string Action { get; set; } = "";
    public string? TargetRef { get; set; }
    public string? SpRequestGuid { get; set; }
    public string DiffJson { get; set; } = "{}";
    public DateTimeOffset CreatedAt { get; set; } = DateTimeOffset.UtcNow;
}

public sealed class SystemSetting
{
    public string Key { get; set; } = "";
    public string ValueJson { get; set; } = "null";
    public bool IsSecret { get; set; }
    public string? UpdatedBy { get; set; }
    public DateTimeOffset UpdatedAt { get; set; } = DateTimeOffset.UtcNow;
}

public sealed class LocalAdmin
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public string Email { get; set; } = "";
    public string PasswordHash { get; set; } = "";
    public bool MustChangePassword { get; set; } = true;
    public Guid? LinkedEntraOid { get; set; }
    public Guid? LinkedEntraTid { get; set; }
    public bool IsEnabled { get; set; } = true;
    public bool LocalPasswordEnabled { get; set; } = true;
    public DateTimeOffset? LastLoginAt { get; set; }
    public DateTimeOffset CreatedAt { get; set; } = DateTimeOffset.UtcNow;
}

public sealed class WorkspaceTemplate
{
    public Guid Id { get; set; } = Guid.NewGuid();
    public Guid? TenantId { get; set; }
    public string WorkloadType { get; set; } = "sharepoint";
    public string Slug { get; set; } = "";
    public string Name { get; set; } = "";
    public string Description { get; set; } = "";
    public string Category { get; set; } = "General";
    public bool RequiresApproval { get; set; }
    public string ParameterSchemaJson { get; set; } = "{}";
    public string ManifestTemplateJson { get; set; } = "{}";
    public bool IsEnabled { get; set; } = true;
    public DateTimeOffset CreatedAt { get; set; } = DateTimeOffset.UtcNow;
    public DateTimeOffset UpdatedAt { get; set; } = DateTimeOffset.UtcNow;
}
