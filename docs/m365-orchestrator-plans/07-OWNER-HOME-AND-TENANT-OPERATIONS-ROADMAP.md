# 07 — Owner Home and Tenant Operations Roadmap

## Goal

Make the existing Owner workspace useful at a glance for an organization managing its own Microsoft 365 tenant. On sign-in, show the tenant's current operational state and point to the existing detail and action sections.

The v6 implementation already has tenant health checks, drift scans, review and attestation state, jobs, and audit history. This plan brings those persisted results together; it does not add parallel monitoring or governance systems.

## Existing implementation to reuse

- `Tenant.LastHealthCheckAt`, `Tenant.LastError`, and `Tenant.ConsentStatus` for connection health.
- `WorkspaceManifest.ApprovalStatus`, `LastDriftStatus`, `AttestationStatus`, `ReviewDueAt`, and `LifecycleState` for workspace governance.
- `Job.Status`, `Job.CreatedAt`, and `AuditLog.CreatedAt` for current work and recent activity.
- `PortalScope` and the Owner authorization policy for tenant data scope and access.
- Existing `/admin` sections and endpoints for details, reports, health checks, and drift scans.

## Work package A — Read-only overview API

Add `GET /api/v1/owner-home`, accessible only to the Owner. Return one summary per tenant record, including tenants still awaiting consent, so a one-tenant install presents one clear summary while existing multi-tenant installs remain supported.

JSON contract: `{ tenants: [...] }`, where each item has `tenantId`, `tenantName`, `defaultDomain`, `consentStatus`, `lastHealthCheckAt`, `lastError`, `workspaceCount`, `pendingApprovalCount`, `driftedCount`, `overdueAttestationCount`, `reviewsDueNext30DaysCount`, `activeJobCount`, `failedJobCountLast7Days`, and `latestAuditAt`. Nullable fields remain `null`; counts are nonnegative integers.

Each tenant summary contains:

- Tenant ID, display name, consent status, last health-check time, and last error.
- Workspace total, pending approval, drifted, overdue attestation, and review due within the next 30 days counts.
- Queued or running job count and failed-terminal or dead-letter job count created in the last seven days.
- Timestamp of the latest audit event, if present.

Use read-only EF Core queries through the existing `PortalScope` and `AsNoTracking`; aggregate by tenant without per-tenant query loops, and do not call Microsoft Graph or SharePoint while rendering this view. Apply tenant scoping before aggregation. Use UTC for the 30-day and seven-day windows. Return an empty tenant list when no tenant is connected.

## Work package B — Owner Home UI

Add a summary section at the top of `/admin` that calls the overview endpoint and displays the returned tenant summaries. For one tenant, make its summary the primary view without requiring a tenant filter. For multiple tenants, render one clearly labeled summary per tenant.

Use semantic headings, readable status text, responsive existing styles, and accessible loading, empty, and error states. Make each count link to the existing relevant section (`#tenants`, `#workspaces`, `#jobs`, or `#audit`). Keep existing tables and controls as the detailed view and source of actions.

## Acceptance checks

1. A single connected tenant is visible on `/admin` without changing a filter.
2. Multiple tenants remain individually identified and scoped.
3. Counts use the persisted statuses and time windows defined above; they do not make a new live tenant call.
4. An Owner can load the endpoint; an unauthenticated or non-Owner caller cannot.
5. The UI links to existing detail sections, and existing admin workflows still load.
6. Tests cover aggregation boundaries, empty state, and Owner authorization using existing test conventions.

## Design constraints

- Reuse ASP.NET Core authorization, EF Core/PostgreSQL, `PortalScope`, and the current static JavaScript and CSS patterns.
- No new tables, migrations, packages, services, schedulers, alert framework, custom health scoring, or external calls.
- Keep the endpoint and UI read-only. Health checks and drift scans remain explicit actions in their existing sections.

## Multi-tenant value roadmap

The application already supports multiple tenant records, health checks, drift scans, package approval and staged rollout, tenant-scoped audit history, governance reports, and notifications. Multi-tenant work should make those controls easier to operate across a fleet and support a team of operators; it should not rebuild them.

### Priority 1 — Fleet triage

Extend Owner Home with portfolio totals and filters/search for tenant status, recorded errors, pending approvals, drift, overdue attestations, reviews due in 30 days, and failed jobs. Count a tenant as needing attention when at least one of those conditions applies; do not add a weighted health score. Keep each result linked to its tenant and existing detail/action section. Use persisted state and existing scheduler outcomes; show timestamps instead of inventing a stale threshold. Keep bulk writes out of the first release.

Acceptance:

- The Owner can find affected tenants from one page and filter to the issue they need to investigate.
- Portfolio totals and the attention count match the per-tenant summaries; combined filters return only tenants matching every selected filter.
- Every count can be traced to the tenant summaries and existing records.
- A tenant-specific action remains explicit and retains the existing approval and audit path.

### Priority 2 — Scoped access for an operations team

Support multiple operator identities with least-privilege access, while retaining the local Owner as a recovery account. Use Entra app roles for coarse capabilities (`TenantViewer`, `TenantOperator`, `TenantApprover`) and explicit configured assignments that bind an operator's Entra tenant and object ID (or a group ID present in the token) to a managed tenant. Bind the configuration with ASP.NET Core options; do not add a custom role engine or database grant UI in the first release. Keep the existing Owner role global and limited to instance administration. Default to no access when a tenant assignment or role is absent; keep approval and mutation endpoints protected by resource-aware authorization.

Acceptance:

- A read-only operator cannot mutate manifests, approve work, or queue changes.
- An approver can approve only within assigned tenant scope.
- An operator can run only the actions granted to their role and tenant scope.
- Owner access remains auditable and tenant isolation tests cover cross-tenant denial.
- Assignment changes are made through deployment configuration and become active after restart; no new database migration is needed.

Use framework authorization policies and claims; do not build a custom user, role, or permission engine. Use resource-based authorization for tenant-scoped records ([ASP.NET Core policy-based authorization](https://learn.microsoft.com/aspnet/core/security/authorization/policies?view=aspnetcore-10.0), [resource-based authorization](https://learn.microsoft.com/aspnet/core/security/authorization/resource-based?view=aspnetcore-10.0)). Microsoft Entra app roles are defined on the app registration and appear in the `roles` token claim; administrators can assign users or groups to those roles ([Add app roles and get them from a token](https://learn.microsoft.com/entra/identity-platform/howto-add-app-roles-in-apps)). Group-based tenant assignments require the group claim to be present; do not add a Microsoft Graph lookup fallback in this release. Keep external identity, local bootstrap recovery, and customer-facing access as distinct authentication paths.

### Priority 3 — Reusable tenant baselines and rollout visibility

Make it easier to apply the same approved configuration to selected tenants. Reuse the existing workspace templates, manifest validation and dry-run plans, approval checks, job queue, and canary/wave/all package rollout. Before adding multi-tenant baseline writes, define an explicit tenant selection and show the per-tenant plan and permission requirements. Require approval before apply and retain each tenant's own job and audit record.

Acceptance:

- The Owner can compare a selected baseline with each selected tenant before changes run.
- A failed or unauthorized tenant does not hide results for other tenants.
- Canary and wave progression can be stopped, and no tenant receives an unapproved change.
- Existing single-tenant workflows continue to work without a fleet setup step.

### Priority 4 — Permission and consent register

Show the app's granted permissions and consent state per tenant in a reviewable inventory. Compare them with the permissions required by enabled workloads and explain which features depend on each permission. Treat permission removal as a deliberate admin action with Microsoft Entra guidance; do not claim that changing the app registration automatically revokes existing grants. Microsoft documents that removing a requested permission does not automatically revoke permissions already granted ([permission update guidance](https://learn.microsoft.com/entra/identity-platform/howto-update-permissions)).

Acceptance:

- The Owner can see the current grant and last consent state for every tenant.
- The app distinguishes requested permissions from grants already present in a tenant.
- Permission changes are explicit, documented, and audited; the app does not silently revoke grants.

### Priority 5 — Tenant-scoped evidence and operational notifications

Extend the existing per-tenant governance report and audit views with date filters and a downloadable tenant-scoped audit export. Reuse the existing audit records and configured allowlisted webhook/SMTP delivery for operational notices about failed jobs, health-check errors, and overdue reviews. Include the tenant identity in every notice. Keep delivery best-effort and record outcomes through the existing job/audit path.

Acceptance:

- An Owner can export audit evidence for one selected tenant and time range without mixing tenant records.
- Notifications identify the affected tenant and link to the relevant admin view.
- Retries use the existing job queue and configured notification destinations; no new notification transport or scheduler is introduced.

### Later assessment — CSP delegated administration

For service providers that manage customer tenants, assess a GDAP-based sign-in and authorization mode as a separate compatibility spike. Map each supported workload and API to the delegated roles and authentication model before implementation. Do not assume GDAP replaces the current app-only certificate flow: Microsoft's guidance describes GDAP as granular, time-bound partner access, and notes that some admin experiences do not support it ([GDAP overview](https://learn.microsoft.com/partner-center/gdap-introduction), [tenant estate guidance](https://learn.microsoft.com/entra/architecture/tenant-estate-guide)).

## Delivery order

1. Owner Home API and UI — implemented.
2. Fleet filters and triage — implemented.
3. Scoped operator roles and tenant authorization — implemented with policy and tenant-isolation tests.
4. Baseline selection and preview, then per-tenant approval — implemented; preparation creates pending manifests without jobs.
5. Permission and consent register — implemented from recorded grants and enabled workload requirements.
6. Date-filtered tenant audit export and operational failure notices — implemented with existing audit, job, webhook, and SMTP paths.
7. Assess GDAP compatibility only if the product will serve CSP-managed customer tenants.

The .NET test suite still needs to run in an environment with the .NET 10 SDK and the configured test services.
