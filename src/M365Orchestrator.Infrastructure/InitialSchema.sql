
CREATE TABLE tenants (
    id                      UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    entra_tenant_id         UUID NOT NULL UNIQUE,
    tenant_name             TEXT NOT NULL,
    default_domain          TEXT NOT NULL,
    spo_root_url            TEXT NOT NULL,
    spo_admin_url           TEXT NOT NULL,
    app_catalog_url         TEXT NULL,
    consent_status          TEXT NOT NULL DEFAULT 'pending_consent', -- pending_consent | active | auth_error | suspended
    granted_scopes_json     JSONB NOT NULL DEFAULT '[]'::jsonb,
    discovered_themes_json  JSONB NOT NULL DEFAULT '[]'::jsonb,
    last_consent_at         TIMESTAMPTZ NULL,
    last_health_check_at    TIMESTAMPTZ NULL,
    last_error              TEXT NULL,
    metadata_json           JSONB NOT NULL DEFAULT '{}'::jsonb,
    created_at              TIMESTAMPTZ NOT NULL DEFAULT now(),
    updated_at              TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE TABLE packages (
    id                          UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    workload_type               TEXT NOT NULL DEFAULT 'sharepoint',
    name                        TEXT NOT NULL,
    solution_id                 UUID NOT NULL,
    version                     TEXT NOT NULL,
    sha256                      TEXT NOT NULL,
    storage_path                TEXT NOT NULL,
    skip_feature_deployment     BOOLEAN NOT NULL DEFAULT true,
    permission_requests_json    JSONB NOT NULL DEFAULT '[]'::jsonb,
    requires_approval           BOOLEAN NOT NULL DEFAULT false,
    approved_at                 TIMESTAMPTZ NULL,
    approved_by                 TEXT NULL,
    created_at                  TIMESTAMPTZ NOT NULL DEFAULT now(),
    UNIQUE (workload_type, solution_id, version)
);

CREATE TABLE tenant_package_deployments (
    id                  UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    tenant_id           UUID NOT NULL REFERENCES tenants(id) ON DELETE CASCADE,
    package_id          UUID NOT NULL REFERENCES packages(id),
    solution_id         UUID NOT NULL,
    deployed_version    TEXT NOT NULL,
    status              TEXT NOT NULL, -- pending | deployed | failed | awaiting_approval
    error_detail        TEXT NULL,
    updated_at          TIMESTAMPTZ NOT NULL DEFAULT now(),
    UNIQUE (tenant_id, solution_id)
);

CREATE TABLE workspace_manifests (
    id                      UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    tenant_id               UUID NOT NULL REFERENCES tenants(id) ON DELETE CASCADE,
    workload_type           TEXT NOT NULL DEFAULT 'sharepoint',
    target_resource_uri     TEXT NOT NULL,
    resource_alias          TEXT NOT NULL,
    ring                    TEXT NOT NULL DEFAULT 'wave_1', -- canary | wave_1 | all
    approval_status         TEXT NOT NULL DEFAULT 'approved', -- draft | pending_approval | approved | rejected
    lifecycle_state         TEXT NOT NULL DEFAULT 'active', -- active | read_only | no_access | archived
    review_due_at           TIMESTAMPTZ NULL,
    manifest_json           JSONB NOT NULL,
    desired_hash            TEXT NOT NULL,
    applied_hash            TEXT NULL,
    last_drift_status       TEXT NOT NULL DEFAULT 'unknown', -- in_sync | drifted | error | unknown
    last_reconciled_at      TIMESTAMPTZ NULL,
    created_at              TIMESTAMPTZ NOT NULL DEFAULT now(),
    updated_at              TIMESTAMPTZ NOT NULL DEFAULT now(),
    UNIQUE (tenant_id, workload_type, target_resource_uri)
);

CREATE TABLE jobs (
    id                      UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    tenant_id               UUID NOT NULL REFERENCES tenants(id) ON DELETE CASCADE,
    workspace_manifest_id   UUID NULL REFERENCES workspace_manifests(id) ON DELETE SET NULL,
    workload_type           TEXT NOT NULL DEFAULT 'sharepoint',
    job_type                TEXT NOT NULL, -- ONBOARD_TENANT | DEPLOY_PACKAGE | RECONCILE_WORKSPACE | DRIFT_SCAN | ROLLOUT_RING | CAPTURE_TEMPLATE
    mode                    TEXT NOT NULL DEFAULT 'apply', -- apply | plan
    payload_json            JSONB NOT NULL DEFAULT '{}'::jsonb,
    status                  TEXT NOT NULL DEFAULT 'queued', -- queued | running | succeeded | failed_retriable | failed_terminal | dead_letter
    attempts                INT NOT NULL DEFAULT 0,
    max_attempts            INT NOT NULL DEFAULT 6,
    run_after               TIMESTAMPTZ NOT NULL DEFAULT now(),
    locked_by               TEXT NULL,
    lease_expires_at        TIMESTAMPTZ NULL,
    last_error              TEXT NULL,
    created_at              TIMESTAMPTZ NOT NULL DEFAULT now(),
    updated_at              TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE INDEX idx_jobs_dequeue ON jobs (status, run_after, created_at)
    WHERE status IN ('queued', 'failed_retriable');

CREATE TABLE audit_logs (
    id                      UUID PRIMARY KEY DEFAULT gen_random_uuid(),
    job_id                  UUID NULL REFERENCES jobs(id) ON DELETE SET NULL,
    tenant_id               UUID NOT NULL REFERENCES tenants(id) ON DELETE CASCADE,
    workspace_manifest_id   UUID NULL REFERENCES workspace_manifests(id) ON DELETE SET NULL,
    workload_type           TEXT NOT NULL DEFAULT 'sharepoint',
    actor_type              TEXT NOT NULL, -- system_worker | customer_admin | operator
    actor_id                TEXT NULL,
    step                    TEXT NOT NULL,
    action                  TEXT NOT NULL, -- noop | create | update | delete | lock | unlock | skip | error
    target_ref              TEXT NULL,
    sp_request_guid         TEXT NULL,
    diff_json               JSONB NOT NULL DEFAULT '{}'::jsonb,
    created_at              TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE INDEX idx_audit_tenant_time ON audit_logs (tenant_id, created_at DESC);

-- Keep job-owned inputs stable across retries, and fence results with a unique lease token.
ALTER TABLE jobs ADD COLUMN lease_token UUID;
ALTER TABLE jobs ADD COLUMN result_json JSONB;
CREATE INDEX idx_jobs_expired ON jobs (lease_expires_at) WHERE status = 'running';
CREATE TABLE consent_nonces (
    nonce TEXT PRIMARY KEY,
    expires_at TIMESTAMPTZ NOT NULL
);
CREATE FUNCTION reject_audit_mutation() RETURNS trigger LANGUAGE plpgsql AS $$
BEGIN
    RAISE EXCEPTION 'audit records are append-only';
END;
$$;
CREATE TRIGGER audit_append_only BEFORE UPDATE OR DELETE OR TRUNCATE ON audit_logs
FOR EACH STATEMENT EXECUTE FUNCTION reject_audit_mutation();
