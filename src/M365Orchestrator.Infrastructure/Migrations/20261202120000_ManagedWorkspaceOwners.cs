using M365Orchestrator.Infrastructure;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;

namespace M365Orchestrator.Infrastructure.Migrations;

[DbContext(typeof(OrchestratorDb))]
[Migration("20261202120000_ManagedWorkspaceOwners")]
public sealed partial class ManagedWorkspaceOwners : Migration
{
    protected override void Up(MigrationBuilder migrationBuilder) => migrationBuilder.AddColumn<string>(
        name: "managed_owners_json",
        table: "workspace_manifests",
        type: "jsonb",
        nullable: false,
        defaultValue: "[]");

    protected override void Down(MigrationBuilder migrationBuilder) =>
        migrationBuilder.DropColumn(name: "managed_owners_json", table: "workspace_manifests");
}
