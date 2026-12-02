namespace M365Orchestrator.Web.Auth;

public sealed class OperatorAuthOptions
{
    public List<TenantGrant> TenantGrants { get; set; } = [];

    public sealed class TenantGrant
    {
        public Guid ManagedTenantId { get; set; }
        public Guid OperatorTenantId { get; set; }
        public Guid SubjectId { get; set; }
        public string Role { get; set; } = "";
    }
}
