# 03 — Idempotent Reconciler & Worker Engine

## 1. Queue Leasing, Concurrency & Retry Semantics
1. **Claiming Jobs**: `M365Orchestrator.Worker` leases queued/retriable jobs from PostgreSQL using `FOR UPDATE SKIP LOCKED`, setting `status = 'running'`, `locked_by = workerId`, `lease_expires_at = now() + interval '3 minutes'`, and `attempts = attempts + 1`.
2. **Distributed Lock**: Worker acquires `m365:lock:tenant:{entraTenantId}` and `m365:lock:resource:{workspaceManifestId}` in Redis with periodic TTL heartbeats.
3. **Workload Dispatch**: Dispatches to the registered `IM365WorkloadProvider` for `job.workload_type` (`SharePointWorkloadProvider` in Phase 1).
4. **Retries & Dry-Run**:
   * Honors `Retry-After` and retries transient `429` / `5xx` / socket errors with jittered exponential backoff up to `max_attempts` (`dead_letter` when exhausted).
   * Marks deterministic auth/permission/validation errors as `failed_terminal`.
   * `mode = "plan"` computes diffs without mutating M365 resources.

---

## 2. Core & SharePoint State Machines

### A. `ONBOARD_TENANT`
1. Acquire Graph app-only token and query `/v1.0/organization`, `/v1.0/sites/root`, and `/v1.0/servicePrincipals(appId='{clientId}')/appRoleAssignments`.
2. Record `tenant_name`, `default_domain`, `spo_root_url`, `spo_admin_url`, and `granted_scopes_json`.
3. Acquire SharePoint app-only token, verify `Sites.FullControl.All` and `SharePointTenantSettings.ReadWrite.All` access, ensure Tenant App Catalog exists (`ITenantAppManager.EnsureTenantAppCatalogAsync()`), and discover existing tenant themes (`GetTenantThemesAsync()`) into `tenants.discovered_themes_json`.
4. Set `consent_status = 'active'` and write audit log.

### B. `DEPLOY_PACKAGE`
1. Verify `.sppkg` SHA-256 in `/data/sppkg_store`.
2. Check declared `webApiPermissionRequests` against `AllowedGraphScopes`; if non-allowlisted and unapproved, set status `awaiting_approval` for operator review.
3. Use `ITenantAppManager` to upload/overwrite (`AddAsync`), deploy (`DeployAsync(appId, skipFeatureDeployment)`), and poll until available in the App Catalog.
4. Record result in `tenant_package_deployments` and `audit_logs`.

### C. `RECONCILE_WORKSPACE` (`SharePointWorkloadProvider`)
1. **Site Creation & Naming/Collision Check**: Check `SiteExistsAsync(siteUrl)`; create `CommunicationSite` or `TeamSite` if absent (applying `namingPolicy` / collision handling), poll until ready, and update `Title` if changed.
2. **Owners, Entra Group Permissions & Guest Sharing**: Reconcile site owners, Entra group role assignments (`Edit` / `Read`), and site sharing capability idempotently.
3. **Hub Site Association**: Join or unjoin hub site according to `hub` configuration.
4. **Theme Application**: Apply `tenantExisting`, `siteBuiltIn`, optional `tenantCustomUpsert`, or `inherit` (`noop`).
5. **Libraries, Lists & Starter Folders**: Ensure libraries/lists exist with versioning settings, and create missing starter folders idempotently without removing existing content.
6. **Site `.sppkg` Installation**: Install or upgrade required packages on the site when `installOnSite == true`.
7. **Scoped Extensions (`UserCustomActions`)**: Match by `(ClientSideComponentId, Location)` within `Site` or `Web` scope; create or update properties in place without duplicating entries.
8. **Modern Pages & Web Parts**: Load/create page (`Home.aspx`, etc.), reconcile sections/web parts in place by `instanceKey` / `webPartId` without wiping user-authored sections, and publish if modified.
9. **Lifecycle Lock State**: Apply `lifecycle.lockState` (`Unlock`, `ReadOnly`, `NoAccess`) and handle `reviewDueAt` / `archiveOnExpiry` rules.
10. **Finalize & Notify**: Update `applied_hash = desired_hash`, `last_drift_status = 'in_sync'`, `last_reconciled_at = now()`, persist `audit_logs` with `SPRequestGuid`, and trigger webhook if configured.

### D. `ROLLOUT_RING`, `DRIFT_SCAN` & `CAPTURE_TEMPLATE`
* **`ROLLOUT_RING`**: Executes `canary` -> `wave_1` -> `all` with failure-rate circuit-breaker pause on excess errors.
* **`DRIFT_SCAN`**: Runs `plan` mode to detect drift (`in_sync` vs `drifted`) and optionally enqueue remediation/notifications.
* **`CAPTURE_TEMPLATE`**: Captures a Golden Site's structure, theme mode/name, libraries, folders, navigation, extensions, and page/web part layout into a reusable `WorkspaceManifest`.
