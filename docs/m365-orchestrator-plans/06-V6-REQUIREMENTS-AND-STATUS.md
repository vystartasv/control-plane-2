# V6 Requirements and Implementation Status

This status follows the supplied v6 specification pack and describes the implementation in this repository.

## WP1 — First-run setup and authentication

| Requirement | Status |
| --- | --- |
| Zero-config Compose startup | Implemented. Compose generates and persists a PostgreSQL credential, starts locally without Entra values, and supports optional Caddy HTTPS. |
| Advisory-locked schema migration | Implemented by the one-shot migrator before web and worker start. |
| Bootstrap operator and credential upgrade | Implemented with ASP.NET Core Identity EF stores, `UserManager`, `SignInManager`, the framework password hasher and lockout, a generated one-time password, forced password rotation, an Identity Owner role, Entra account linking, and local-password disablement. |
| `/setup` wizard | Implemented for bootstrap login, Owner email/password setup, authenticator QR or manual-key enrollment with recovery codes, certificate generation or existing PFX upload, public `.cer` download, Entra token verification, and persisted setup completion. Uploaded PFX keys are re-exported with a generated password encrypted in `system_settings`. |
| Entra consent and onboarding | The setup wizard supports the Owner’s Entra app registration, certificate, and token test. Customer self-service onboarding is deferred; connect and manage tenants from the single Owner admin workspace. |

Authentication uses ASP.NET Core Identity for local accounts, password hashing, lockout, cookies, and roles; ASP.NET Core OpenID Connect middleware for Entra sign-in; and MSAL for app-only token acquisition and caching. The certificate assertion needed by OIDC code redemption is serialized and signed by Microsoft IdentityModel. The customer admin-consent callback keeps its application-specific one-time, tenant-bound state validation.

## WP2 — App Catalog and rollout

| Requirement | Status |
| --- | --- |
| Package intake and approval | Implemented: `.sppkg` validation, metadata extraction, SHA-256 storage, permission review, and operator approval. |
| Tenant onboarding | Implemented for consent, permissions, App Catalog discovery, and theme and sensitivity-label discovery. |
| Staged rollout | Implemented for canary, wave, and all rings with failure thresholds. |

## WP3 — Manifests, requests, and governance

| Requirement | Status |
| --- | --- |
| SharePoint reconciliation | Implemented for supported v1.1 fields: site lifecycle, collisions, title, app-managed owner additions/removals, groups, sharing, hub, theme, quotas, sensitivity labels, libraries/folders, packages, extensions, pages/web parts, and lifecycle locks. Owner removals are restricted to principals recorded by this app; historical and manually assigned owners are preserved. |
| Owner enforcement and health | Minimum owner counts, daily Graph account health checks, orphaned-owner attestation status, and active-owner checks before removing app-managed owners are implemented. Owners created before the owner ledger migration remain untracked and are preserved. |
| Seeded templates and `/request` | Four PostgreSQL-backed templates and tenant-scoped intake include aliases, two owners, hub and discovered theme selection, risk-based approval, and attestation. `client-portal` includes a branded SPFx Application Customizer and solution reference; build `m365-brand-header/sharepoint/solution/m-365-brand-header.sppkg` and deploy it to the connected tenant App Catalog before reconciliation. `department-hub` includes a home page with Hero and Quick Links web parts. Alias preview checks known manifests and live SharePoint paths. The redirect tenant query is validated against the signed-in tenant. |
| Approver notifications | Implemented through configured allowlisted HTTPS webhooks and allowlisted SMTP recipients. Operators manage destinations and encrypted SMTP credentials in `/admin/settings`. |
| Drift and governance scheduling | Implemented for daily drift scans, attestation and reminders, owner health checks, and overdue auto-lock through the reconcile path. |
| Governance reports and Golden Site capture | Implemented as tenant-scoped HTML/PDF reports and capture of supported SharePoint content. Capture limits are documented in `README.md`. |

## WP4 — Portals, settings, and evaluation mode

| Requirement | Status |
| --- | --- |
| Admin workspace and access | Implemented as one Owner admin workspace for connected tenants, package approval, jobs, audit, manifests, requests, and governance. Customer self-service pages and customer roles are deferred; the Owner role is the only interactive role in this release. |
| Dynamic settings and certificate rotation | Implemented for database-backed notification, scope, scheduler, and demo settings; encrypted secrets; and generate, verify, activate, and retire certificate slots. Workers reload persistent settings before processing each job. |
| Demo mode | Implemented for evaluation banner, tenant workspace and hourly job limits, configurable tenant lifetime, expiration, and expired manifest/job/audit cleanup. |
| Metrics and operations | Implemented for `/healthz`, aggregate `/metrics`, setup, requests, attestation, and governance reports. |
| README and verification | The current .NET 10 Release build passes with 0 warnings. The current local test run passes 28 tests; 4 are skipped because Redis is unavailable or macOS cannot import the test certificate. A disposable local PostgreSQL run applied and rolled back the Identity migration; ASP.NET Core Identity verified the converted legacy password hash, and rollback restored the original hash. Earlier local Compose health/setup/metrics smoke checks pass. No live M365 tenant deployment has been validated in this checkout. |

## Release verification

The v6 migrations add settings, local-admin, template, governance, and app-managed owner tracking schema. The Identity migration also adds framework tables/columns and converts validated legacy PBKDF2 hashes to ASP.NET Core Identity format while preserving passwords. The migration was tested on a disposable local PostgreSQL database; no production migration was applied in this checkout.

| Release evidence | Result |
| --- | --- |
| Source tag | [`v6.0.0`](https://github.com/vystartasv/control-plane-2/releases/tag/v6.0.0) points to `9d0a5e4919ad775d32e95db232f4e14ac397cd27`. |
| Repository and license | Public GitHub repository; GitHub license API reports MIT. |
| CI | [Release workflow](https://github.com/vystartasv/control-plane-2/actions/runs/46779887688) passed build, tests, and image publication for that source SHA. |
| Web image | `ghcr.io/vystartasv/m365-orchestrator-web:v6.0.0`, index digest `sha256:3f7a78ab470af8155bf97d975407feac83201ba453d289636d7742c06d0364ac`. |
| Worker image | `ghcr.io/vystartasv/m365-orchestrator-worker:v6.0.0`, index digest `sha256:2000559db9147c49254d205aeb392d2f8286a583a6aaadca0075f0a8f97b318f`. |
| Platforms and smoke | Both images publish `linux/amd64` and `linux/arm64`. The published arm64 images were pulled and started with Compose; `/healthz`, `/setup`, and `/metrics` returned HTTP 200. |
| Production deployment | See the current release and deployment evidence maintained by the project owner. No M365 tenant write or backup is performed by the first-run setup flow. |

Live tenant rendering and App Catalog behavior for the new templates remain unverified because no tenant test was run. Historical site owners that predate the owner ledger remain deliberately untracked and are not removed. No production deployment, migration, tenant write, or backup was performed in this checkout.
