# 04 — Web Portal UI & Minimal API Contract

## 1. Unified `.NET 10` Web Host (`M365Orchestrator.Web`)
Serves **Blazor Server** UI and **ASP.NET Core Minimal API** endpoints from one container, sharing domain/application services and `IM365WorkloadProvider` plugins.

---

## 2. Customer M365 Admin Experience (`/onboarding`)
* **Connect Tenant**: Entra OIDC login (`CustomerAdmin`) + `/adminconsent` redirect requesting `Sites.FullControl.All`, `SharePointTenantSettings.ReadWrite.All`, and `Directory.Read.All`.
* **Tenant Health & Discovered Capabilities**: Shows `consent_status`, `granted_scopes_json`, `spo_root_url`, `spo_admin_url`, Tenant App Catalog status, and `discovered_themes_json`.
* **Workspace Provisioning & Management**: Create/update SharePoint workspaces from templates or manifests (selecting existing tenant themes, built-in themes, or default inheritance; configuring owners, group permissions, sharing, hub joins, libraries/folders, SPFx apps/extensions, and lifecycle lock state) and view tenant-scoped jobs and audit logs.

---

## 3. Operator Control Plane (`/admin`)
* **Tenants**: Inspect assigned tenants, recorded grants, workload requirements, consent state, health status, discovered themes, and trigger `ONBOARD_TENANT` or `DRIFT_SCAN` when authorized.
* **Packages**: Upload `.sppkg` bundles, inspect extracted `solution_id`, `version`, `sha256`, and `webApiPermissionRequests`, approve gated permissions, and run `DEPLOY_PACKAGE` or `ROLLOUT_RING` (`canary` -> `wave_1` -> `all`).
* **Manifests, Baselines, Golden Capture & Diffs**: Preview reusable templates across selected tenants, prepare separate pending manifests, run `CAPTURE_TEMPLATE` on Golden Sites, execute `mode = "plan"` dry-run diffs, approve pending requests, and inspect drift status.
* **Jobs & Audit Logs**: Filter/retry failed or dead-lettered jobs and inspect `audit_logs` with `SPRequestGuid`.
* **Owner home**: Review portfolio totals and filter tenants by consent state, recorded errors, approvals, drift, attestations, reviews, and failed jobs.

Access uses the local Owner for global recovery and Entra app roles for tenant-level `TenantViewer`, `TenantOperator`, and `TenantApprover` capabilities. Each role also requires a matching configured tenant grant.

---

## 4. Minimal API Endpoints (`/api/v1`)
* `GET /healthz`
* `GET /auth/consent/start` & `GET /auth/consent/callback`
* `GET /api/v1/session`, `GET /api/v1/tenants`, and `GET /api/v1/owner-home` *(Owner)*
* `POST /api/v1/tenants/{tenantId}/health-check` and `POST /api/v1/tenants/{tenantId}/drift-scan` *(assigned TenantOperator)*
* `GET /api/v1/tenants/{tenantId}/permission-register`
* `POST /api/v1/baselines/preview` and `POST /api/v1/baselines/prepare`
* `POST /api/v1/packages` *(Owner)* & `POST /api/v1/packages/{packageId}/deploy` *(Owner)*
* `GET /api/v1/manifests` & `POST /api/v1/manifests`
* `POST /api/v1/manifests/{manifestId}/plan`
* `POST /api/v1/manifests/{manifestId}/reconcile`
* `POST /api/v1/manifests/{manifestId}/lifecycle`
* `POST /api/v1/tenants/{tenantId}/capture`
* `POST /api/v1/rollouts` *(Operator)*
* `GET /api/v1/jobs/{jobId}` & `POST /api/v1/jobs/{jobId}/retry`
* `GET /api/v1/audit-logs` *(optional `tenantId`, `jobId`, `from`, and exclusive `to` filters)*
* `GET /api/v1/tenants/{tenantId}/audit-export.csv?from=...&to=...` *(tenant-scoped; end time is exclusive)*
