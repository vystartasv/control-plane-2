using Microsoft.EntityFrameworkCore.Migrations;

namespace M365Orchestrator.Infrastructure.Migrations;

public partial class Initial : Migration
{
    protected override void Up(MigrationBuilder migrationBuilder)
    {
        using var stream = typeof(Initial).Assembly.GetManifestResourceStream(
            "M365Orchestrator.Infrastructure.InitialSchema.sql")!;
        using var reader = new StreamReader(stream);
        migrationBuilder.Sql(reader.ReadToEnd());
    }

    protected override void Down(MigrationBuilder migrationBuilder)
    {
        migrationBuilder.Sql("""
            DROP TABLE consent_nonces, audit_logs, jobs, workspace_manifests,
                tenant_package_deployments, packages, tenants;
            DROP FUNCTION reject_audit_mutation();
            """);
    }
}
