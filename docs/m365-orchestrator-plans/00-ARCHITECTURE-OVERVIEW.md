# 00 — Architecture Overview & System Design ("Do-All" M365 Engine, Starting with SharePoint)

## 1. Vision & Strategic Positioning
The **Microsoft 365 Multi-Tenant Orchestrator (`M365Orchestrator`)** is a self-hosted control plane and idempotent desired-state reconciliation engine running inside **Docker on a Hetzner Linux host**.

### Why Build This System
* **Repeatable Multi-Tenant Delivery:** Turns custom Microsoft 365 / SharePoint Online provisioning (site collections, tenant/site themes, SPFx `.sppkg` solutions, web parts, extensions, libraries, folders, permissions, hub joins, navigation, and lifecycle controls) into a deterministic, auditable pipeline.
* **Safe Continuous Updates:** Push `.sppkg` updates, theme changes, extension updates, and manifest rollouts across customer tenants using staged rings (`canary` -> `wave_1` -> `all`) with circuit-breaker halts and dry-run (`plan`) diffs.
* **Low, Predictable Operating Cost on Hetzner:** Runs inside Docker on a Linux host with a lean container footprint while supporting high-value recurring services (Managed SPFx & Theme-as-a-Service, Automated Drift & Permission/Governance Hygiene Audits, One-Click Project/Client Room Self-Service, and Golden Site Template Cloning).

### "Do-All" M365 Core, SharePoint-First (`IM365WorkloadProvider`)
* **Phase 1 (Immediate Build Target — SharePoint Online):** Full lifecycle provisioning, `.sppkg` App Catalog deployment, SPO-native theme handling (`tenantExisting`, `siteBuiltIn`, optional `tenantCustomUpsert`, or `inherit`), SPFx web parts & extensions, document libraries/lists & starter folders, owners/group permissions/guest sharing, hub site association, lifecycle lock states (`Unlock`, `ReadOnly`, `NoAccess`), drift scanning, and Golden Site template capture.
* **Phase 2+ (Drop-In Workload Expansion):** Adding **Microsoft Teams**, **Entra ID Groups**, **Exchange Online**, or **Purview / Governance** plugs into the exact same queue, X.509 certificate auth, multi-tenant isolation, approval workflow, ring rollout engine, and audit log via a new `IM365WorkloadProvider` implementation.

---

## 2. Hetzner Docker Topology
Everything runs inside Docker on a single Hetzner Linux host behind **Caddy** (automatic TLS), with strict separation between control plane, worker execution, durable state, secrets, and backups.

```text
+-----------------------------------------------------------------------------+
|                        CUSTOMER & OPERATOR CLIENTS                          |
|  * Customer M365 Admin -> /onboarding (Entra OIDC + /adminconsent)          |
|  * Customer End Users  -> Native M365 / SharePoint Online                   |
|  * System Operators    -> /admin (Packages, Rings, Diffs, Audit, Drift)     |
+--------------------------------------┬--------------------------------------+
                                       │ HTTPS (443)
+--------------------------------------▼--------------------------------------+
|                    HETZNER HOST (DOCKER COMPOSE STACK)                       |
|                                                                             |
|  +-----------------------+     +------------------------------------------+ |
|  | caddy                 |────▶| web (M365Orchestrator.Web - .NET 10)     | |
|  | TLS + Reverse Proxy   |     | * Blazor Server UI (/onboarding, /admin) | |
|  +-----------------------+     | * Minimal API (/api/v1/*, /auth/*)       | |
|                                +-------------------┬----------------------+ |
|  +-----------------------+                         │ Enqueue / Query State  |
|  | migrator (init job)   |     +-------------------▼----------------------+ |
|  | EF Core Migrate & Exit|     | worker (M365Orchestrator.Worker - .NET10)| |
|  +-----------+-----------+     | * Leases jobs via PG SKIP LOCKED         | |
|              │                 | * Acquires Redis distributed locks       | |
|              ▼                 | * Dispatches to IM365WorkloadProviders   | |
|  +-----------------------+     +-------------------┬----------------------+ |
|  | postgres (PG 16)      |◀────────────────────────┤                          |
|  | * Source of truth for |                         │ Locks + Wakeup Pub/Sub   |
|  |   jobs, state, audit  |     +-------------------▼----------------------+ |
|  +-----------▲-----------+     | redis (Redis 7)                          | |
|              │                 | * Per-tenant & per-resource mutex locks  | |
|  +-----------+-----------+     | * Non-durable cache / wakeup signals     | |
|  | backup (scheduled)    |     +------------------------------------------+ |
|  | pg_dump + sppkg sync  |                                                  |
|  | to off-host storage   |  Mounted Volumes & Docker Secrets:                 |
|  +-----------------------+  * /run/secrets/entra_cert_primary.pfx (ro)     |
|                             * /run/secrets/entra_cert_secondary.pfx (ro)   |
|                             * /data/sppkg_store (versioned .sppkg files)   |
+--------------------------------------┬--------------------------------------+
                                       │ OAuth 2.0 Client Credentials (X.509)
                                       ▼
+-----------------------------------------------------------------------------+
|                 MICROSOFT 365 (PER CUSTOMER TENANT)                        |
|  * Microsoft Entra ID (Multi-tenant App Registration + Customer SPs)        |
|  * SharePoint Online & Admin Center (Phase 1 Workload Provider)             |
|  * Future Workload Providers: Teams, Groups, Exchange, Purview              |
+-----------------------------------------------------------------------------+
```

### Container Responsibilities
1. **`caddy`**: Automatic TLS termination, security headers, and reverse proxy to `web`.
2. **`migrator`**: Short-lived container (`restart: "no"`) running EF Core migrations against `postgres` on startup; `web` and `worker` wait until `migrator` exits with status `0`.
3. **`web` (`M365Orchestrator.Web`)**: Single `.NET 10` host serving Blazor Server pages (`/onboarding` for Customer Admins, `/admin` for Operators) and REST/JSON Minimal API endpoints (`/api/v1/*`, `/auth/*`).
4. **`worker` (`M365Orchestrator.Worker`)**: `.NET 10` background service leasing jobs from PostgreSQL, acquiring distributed locks in Redis, dispatching to workload providers (`SharePointWorkloadProvider` first), and running scheduled drift scans and lifecycle checks.
5. **`postgres` (`postgres:16-alpine`)**: Durable system of record for tenants, granted scopes, packages, workspace manifests, approval states, job queue leases, and immutable audit logs.
6. **`redis` (`redis:7-alpine`)**: Fast distributed locking (`SET key token NX PX ttl`) and job wakeup signals. **Not** treated as durable job storage.
7. **`backup`**: Scheduled backup sidecar running encrypted daily `pg_dump` snapshots and `/data/sppkg_store` backups to off-host storage.

---

## 3. Core Extensibility Abstraction (`IM365WorkloadProvider`)
* **`WorkspaceManifest`**: Desired-state envelope per customer tenant (`workloadType = "sharepoint"` in Phase 1; extensible to `"teams"`, `"entra_group"`, `"m365_bundle"`).
* **`IM365WorkloadProvider`**:
  * `string WorkloadType { get; }`
  * `IReadOnlyList<string> RequiredPermissions { get; }`
  * `Task<ValidationResult> ValidateManifestAsync(JsonElement spec, CancellationToken ct)`
  * `Task<PlanResult> PlanAsync(TenantContext tenant, WorkspaceManifest manifest, CancellationToken ct)`
  * `Task<ApplyResult> ApplyAsync(TenantContext tenant, WorkspaceManifest manifest, CancellationToken ct)`
  * `Task<JsonElement> CaptureStateAsync(TenantContext tenant, string targetResourceUri, CancellationToken ct)`

---

## 4. Non-Negotiable Engineering Rules
1. **Certificate-Only App-Only Auth (No Client Secrets, No Legacy ACS)**: SharePoint Online app-only access uses Microsoft Entra ID with X.509 certificates. Legacy SharePoint ACS (`appregnew.aspx` / `appinv.aspx`) is retired and prohibited.
2. **Idempotent & Non-Destructive Reconciliation**: Every operation checks current state first, updates managed items in place, and preserves user-authored page sections and existing files.
3. **Zero Secrets in Git or Container Images**: Private `.pfx` certificates and passphrases are mounted at runtime via Docker secrets (`/run/secrets/...`).
4. **Full Auditability**: Every state transition logs `job_id`, `tenant_id`, `resource_uri`, `action`, diff details, and SharePoint `SPRequestGuid` where available.
