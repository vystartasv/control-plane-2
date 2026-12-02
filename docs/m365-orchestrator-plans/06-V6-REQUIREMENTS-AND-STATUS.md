# V6 Requirements and Implementation Status

This status follows the supplied v6 specification pack and describes the implementation in this repository.

## WP1 — First-run setup and authentication

| Requirement | Status |
| --- | --- |
| Zero-config Compose startup | Implemented. Compose generates and persists a PostgreSQL credential, starts locally without Entra values, and supports optional Caddy HTTPS. |
| Advisory-locked schema migration | Implemented by the one-shot migrator before web and worker start. |
| Bootstrap operator and credential upgrade | Implemented with a generated one-time password, PBKDF2 hash, forced password rotation, Entra account linking, and local-password disablement. |
| `/setup` wizard | Implemented for credential setup, certificate generation or existing PFX upload, public `.cer` download, Entra token verification, and persisted setup completion. Uploaded PFX keys are re-exported with a generated password encrypted in `system_settings`. |
| Entra consent and onboarding | Implemented for customer admin consent, tenant permission discovery, and tenant-scoped approver management. |

## WP2 — App Catalog and rollout

| Requirement | Status |
| --- | --- |
| Package intake and approval | Implemented: `.sppkg` validation, metadata extraction, SHA-256 storage, permission review, and operator approval. |
| Tenant onboarding | Implemented for consent, permissions, App Catalog discovery, and theme and sensitivity-label discovery. |
| Staged rollout | Implemented for canary, wave, and all rings with failure thresholds. |

## WP3 — Manifests, requests, and governance

| Requirement | Status |
| --- | --- |
| SharePoint reconciliation | Implemented for the supported v1.1 fields: site lifecycle, collisions, title, owners and groups, sharing, hub, theme, quotas, sensitivity labels, libraries/folders, packages, extensions, pages/web parts, and lifecycle locks. SharePoint service behavior remains subject to the granted app permissions and tenant capabilities. |
| Owner enforcement and health | Implemented for distinct minimum owners, daily Graph account health checks, and orphaned-owner attestation status. |
| Seeded templates and `/request` | Implemented with four PostgreSQL-backed templates, tenant-scoped intake, aliases, owners, hub and discovered theme selection, risk-based approval, and attestation. |
| Approver notifications | Implemented through configured allowlisted HTTPS webhooks and allowlisted SMTP recipients. Operators manage destinations and encrypted SMTP credentials in `/admin/settings`. |
| Drift and governance scheduling | Implemented for daily drift scans, attestation and reminders, owner health checks, and overdue auto-lock through the reconcile path. |
| Governance reports and Golden Site capture | Implemented as tenant-scoped HTML/PDF reports and capture of supported SharePoint content. Capture limits are documented in `README.md`. |

## WP4 — Portals, settings, and evaluation mode

| Requirement | Status |
| --- | --- |
| Operator and customer portals | Implemented for onboarding, package approval, jobs, audit, manifests, requests, and tenant governance. |
| Dynamic settings and certificate rotation | Implemented for database-backed notification, scope, scheduler, and demo settings; encrypted secrets; and generate, verify, activate, and retire certificate slots. Workers load persistent settings at startup, so notification and workload configuration changes require a worker restart. |
| Demo mode | Implemented for evaluation banner, tenant workspace and hourly job limits, configurable tenant lifetime, expiration, and expired manifest/job/audit cleanup. |
| Metrics and operations | Implemented for `/healthz`, aggregate `/metrics`, setup, requests, attestation, and governance reports. |
| README and verification | Implemented. Linux .NET 10 Release build and all 30 tests pass; local Compose config and HTTP health/setup/metrics smoke checks pass. No live M365 tenant deployment has been validated in this checkout. |

## Release verification

The v6 migration adds settings, local-admin, template, and governance schema. Its `Up` path is additive and has been applied only to local test/Compose databases.

| Release evidence | Result |
| --- | --- |
| Source tag | [`v6.0.0`](https://github.com/vystartasv/control-plane-2/releases/tag/v6.0.0) points to `9d0a5e4919ad775d32e95db232f4e14ac397cd27`. |
| Repository and license | Public GitHub repository; GitHub license API reports MIT. |
| CI | [Release workflow](https://github.com/vystartasv/control-plane-2/actions/runs/46779887688) passed build, tests, and image publication for that source SHA. |
| Web image | `ghcr.io/vystartasv/m365-orchestrator-web:v6.0.0`, index digest `sha256:3f7a78ab470af8155bf97d975407feac83201ba453d289636d7742c06d0364ac`. |
| Worker image | `ghcr.io/vystartasv/m365-orchestrator-worker:v6.0.0`, index digest `sha256:2000559db9147c49254d205aeb392d2f8286a583a6aaadca0075f0a8f97b318f`. |
| Platforms and smoke | Both images publish `linux/amd64` and `linux/arm64`. The published arm64 images were pulled and started with Compose; `/healthz`, `/setup`, and `/metrics` returned HTTP 200. |
| Production deployment | No production migration, M365 tenant write, or backup has been performed. The existing VPS routes its current hostnames through Nginx, and no M365 hostname/DNS record or tenant application is configured for this service. |

Production deployment remains gated on the owner identifying the public HTTPS hostname and the Entra tenant/application registration to connect. The existing VPS Nginx already owns ports 80 and 443, so Compose Caddy cannot bind those ports directly.
