using Microsoft.EntityFrameworkCore.Migrations;

namespace M365Orchestrator.Infrastructure.Migrations;

public partial class V6BootstrapAndGovernance : Migration
{
    protected override void Up(MigrationBuilder migrationBuilder) => migrationBuilder.Sql("""
        ALTER TABLE tenants
            ADD COLUMN IF NOT EXISTS discovered_labels_json JSONB NOT NULL DEFAULT '[]'::jsonb,
            ADD COLUMN IF NOT EXISTS default_approvers_json JSONB NOT NULL DEFAULT '[]'::jsonb,
            ADD COLUMN IF NOT EXISTS is_demo_tenant BOOLEAN NOT NULL DEFAULT false,
            ADD COLUMN IF NOT EXISTS expires_at TIMESTAMPTZ NULL;

        CREATE TABLE IF NOT EXISTS system_settings (
            key TEXT PRIMARY KEY,
            value_json JSONB NOT NULL,
            is_secret BOOLEAN NOT NULL DEFAULT false,
            updated_by TEXT NULL,
            updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
        );

        CREATE TABLE IF NOT EXISTS local_admins (
            id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
            email TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            must_change_password BOOLEAN NOT NULL DEFAULT true,
            linked_entra_oid UUID NULL,
            linked_entra_tid UUID NULL,
            is_enabled BOOLEAN NOT NULL DEFAULT true,
            last_login_at TIMESTAMPTZ NULL,
            created_at TIMESTAMPTZ NOT NULL DEFAULT now()
        );
        ALTER TABLE local_admins ADD COLUMN IF NOT EXISTS local_password_enabled BOOLEAN NOT NULL DEFAULT true;

        CREATE TABLE IF NOT EXISTS workspace_templates (
            id UUID PRIMARY KEY DEFAULT gen_random_uuid(),
            tenant_id UUID NULL REFERENCES tenants(id) ON DELETE CASCADE,
            workload_type TEXT NOT NULL DEFAULT 'sharepoint',
            slug TEXT NOT NULL,
            name TEXT NOT NULL,
            description TEXT NOT NULL,
            category TEXT NOT NULL DEFAULT 'General',
            requires_approval BOOLEAN NOT NULL DEFAULT false,
            parameter_schema_json JSONB NOT NULL DEFAULT '{}'::jsonb,
            manifest_template_json JSONB NOT NULL,
            is_enabled BOOLEAN NOT NULL DEFAULT true,
            created_at TIMESTAMPTZ NOT NULL DEFAULT now(),
            updated_at TIMESTAMPTZ NOT NULL DEFAULT now()
        );
        CREATE UNIQUE INDEX IF NOT EXISTS idx_workspace_templates_global_slug
            ON workspace_templates (slug) WHERE tenant_id IS NULL;
        CREATE UNIQUE INDEX IF NOT EXISTS idx_workspace_templates_tenant_slug
            ON workspace_templates (tenant_id, slug) WHERE tenant_id IS NOT NULL;

        ALTER TABLE workspace_manifests
            ADD COLUMN IF NOT EXISTS template_id UUID NULL REFERENCES workspace_templates(id) ON DELETE SET NULL,
            ADD COLUMN IF NOT EXISTS requested_by TEXT NULL,
            ADD COLUMN IF NOT EXISTS approved_by TEXT NULL,
            ADD COLUMN IF NOT EXISTS attestation_status TEXT NOT NULL DEFAULT 'valid',
            ADD COLUMN IF NOT EXISTS last_attested_at TIMESTAMPTZ NULL;
        """);

    protected override void Down(MigrationBuilder migrationBuilder) => migrationBuilder.Sql("""
        ALTER TABLE workspace_manifests
            DROP COLUMN IF EXISTS last_attested_at,
            DROP COLUMN IF EXISTS attestation_status,
            DROP COLUMN IF EXISTS approved_by,
            DROP COLUMN IF EXISTS requested_by,
            DROP COLUMN IF EXISTS template_id;
        DROP TABLE IF EXISTS workspace_templates;
        DROP TABLE IF EXISTS local_admins;
        DROP TABLE IF EXISTS system_settings;
        ALTER TABLE tenants
            DROP COLUMN IF EXISTS expires_at,
            DROP COLUMN IF EXISTS is_demo_tenant,
            DROP COLUMN IF EXISTS default_approvers_json,
            DROP COLUMN IF EXISTS discovered_labels_json;
        """);
}
