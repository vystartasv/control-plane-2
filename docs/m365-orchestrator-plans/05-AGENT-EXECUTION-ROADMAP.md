# 05 — Agent Execution Roadmap & Acceptance Gates

## 1. Repository & Solution Layout
```text
/
├── docker-compose.yml
├── Caddyfile
├── .env.example
├── secrets/                                      # Local dev placeholder only; gitignored
├── data/sppkg_store/                             # Volume mount for versioned .sppkg files
├── docs/                                         # This specification pack
├── src/
│   ├── M365Orchestrator.Domain/                  # Entities, WorkspaceManifest, IM365WorkloadProvider
│   ├── M365Orchestrator.Infrastructure/          # EF Core (PG 16), Redis lock/wakeup, X509 Auth
│   ├── M365Orchestrator.Workloads.SharePoint/    # Phase 1 Provider: PnP.Core reconcilers & Capture
│   ├── M365Orchestrator.Web/                     # .NET 10 Blazor Server UI + Minimal API + Auth
│   └── M365Orchestrator.Worker/                  # .NET 10 Background worker (lease queue & rings)
└── tests/
    └── M365Orchestrator.Tests/                   # Validation, diff engine, auth/scope & lease tests
```

---

## 2. Sequenced Work Packages for Implementation Agents

### Work Package 1: Core M365 Foundation, Docker Stack & Multi-Tenant X.509 Auth
* Create `docker-compose.yml` (`caddy`, `migrator`, `web`, `worker`, `postgres`, `redis`, `backup`), `Caddyfile`, and `.env.example`.
* Implement EF Core entities, migrations, PostgreSQL `FOR UPDATE SKIP LOCKED` job leasing, and Redis per-tenant/resource locks.
* Implement `IM365WorkloadProvider` registry and in-memory Linux `X509CertificateLoader` (`EphemeralKeySet`) with primary/secondary rotation support.
* Implement Entra OIDC auth (`CustomerAdmin` + `Operator` policies) and `/auth/consent/start` + `/auth/consent/callback`.

### Work Package 2: `.sppkg` Store, App Catalog Deployment & Ring Rollouts
* Implement `.sppkg` upload and `AppManifest.xml` parser (`solution_id`, `version`, `skip_feature_deployment`, `webApiPermissionRequests`).
* Enforce `AllowedGraphScopes` check and operator approval gate.
* Implement `ONBOARD_TENANT` (discovering root/admin URLs, `granted_scopes_json`, Tenant App Catalog, and `discovered_themes_json`) and `DEPLOY_PACKAGE` (`ITenantAppManager` upload/deploy + propagation polling).
* Implement `ROLLOUT_RING` (`canary` -> `wave_1` -> `all`) with failure-rate circuit breaker.

### Work Package 3: `SharePointWorkloadProvider` Reconciler, Capture & Dry-Run Diff Engine
* Implement SharePoint `WorkspaceManifest` v1.0 validation and `desired_hash` calculation.
* Implement dry-run (`mode = "plan"`) diff engine and `RECONCILE_WORKSPACE` covering site creation & collision handling, owners/group permissions/sharing, hub site join/unjoin, SPO-native/site/custom/inherited themes, libraries/lists & starter folders, site `.sppkg` installation, scoped `UserCustomActions`, non-destructive modern page & web part reconciliation, lifecycle lock states (`Unlock`, `ReadOnly`, `NoAccess`), `DRIFT_SCAN`, and `CAPTURE_TEMPLATE`.

### Work Package 4: Customer Onboarding UI (`/onboarding`), Operator Admin UI (`/admin`) & Tests
* Build Customer Admin (`/onboarding`) and Operator Admin (`/admin`) Blazor Server pages + Minimal API endpoints.
* Add unit and integration tests covering tenant isolation, permission scope enforcement, idempotent re-runs, `429` retry/backoff, and dry-run diffs.

---

## 3. Handover Acceptance Criteria
1. **Workload Extensibility**: Adding new M365 workloads later requires implementing `IM365WorkloadProvider` without altering core queue, auth, or tenant isolation layers.
2. **Zero Secrets in Repo or Image**: `.pfx` files and passphrases are mounted at runtime via Docker secrets/env; excluded from Git and images.
3. **Permissions & Certificate Auth**: Entra app registration uses multi-tenant X.509 certificate auth with `Sites.FullControl.All` and `SharePointTenantSettings.ReadWrite.All` (SharePoint Online) plus `Sites.FullControl.All` and `Directory.Read.All` (Microsoft Graph).
4. **SPO-Native Theme Support**: Defaults to existing SPO tenant themes (`tenantExisting`), site built-ins (`siteBuiltIn`), or inheritance (`inherit`), with optional custom tenant theme upsert (`tenantCustomUpsert`).
5. **Idempotency & Non-Destructive Updates**: Re-running `RECONCILE_WORKSPACE` is idempotent, avoids duplicate custom actions/folders/web parts, and preserves user-authored page sections.
