# M365 Orchestrator

A self-hosted Microsoft 365 control plane built on .NET 10. It onboards SharePoint tenants with Entra certificate authentication, stages SPFx package deployments, and reconciles workspaces from versioned JSON manifests.

The [implementation plans](docs/m365-orchestrator-plans/00-ARCHITECTURE-OVERVIEW.md) describe the product and service layout. See the [v6 requirements and implementation status](docs/m365-orchestrator-plans/06-V6-REQUIREMENTS-AND-STATUS.md) for the current scope and remaining work.

## Configure Entra

1. Register one Microsoft Entra application for accounts in any organizational directory. Verify the publisher before onboarding customer tenants.
2. Add Web redirect URIs `https://<host>/signin-oidc` and `https://<host>/auth/consent/callback`. Attach the public half of an RSA certificate.
3. Configure **application** permissions for both resources:

   | Resource | Application permissions |
   | --- | --- |
   | Office 365 SharePoint Online | `Sites.FullControl.All`, `SharePointTenantSettings.ReadWrite.All` |
   | Microsoft Graph | `Sites.FullControl.All`, `Directory.Read.All` |

   SharePoint Online uses the role on its own resource for App Catalog writes. [Microsoft App Catalog permissions guidance](https://learn.microsoft.com/en-us/sharepoint/dev/spfx/tenant-app-catalog-app-only-permissions)
4. For a single tenant, create the local Owner account through `/setup`; it remains the global recovery account. For an operations team, define the Entra app roles `TenantViewer`, `TenantOperator`, and `TenantApprover`, then assign each operator or group in the managed tenant. Add one `OperatorAuth__TenantGrants__N__...` configuration entry per assignment:

   | Setting suffix | Value |
   | --- | --- |
   | `ManagedTenantId` | Entra tenant ID being managed |
   | `OperatorTenantId` | `tid` claim from the operator's sign-in token |
   | `SubjectId` | User `oid`, or a group ID present in the token's `groups` claim |
   | `Role` | One of the three app roles above |

   The assignment becomes active after restart and requires both the matching app-role claim and tenant grant. Group assignments need the group ID in the token; the app does not query Microsoft Graph as a fallback. In Docker Compose, pass these keys through the `web.environment` section of a private override file. Keep the local Owner separate from tenant operator assignments.

## Run on Linux

From a clean checkout, start the stack without creating secrets or entering Entra values:

```sh
docker compose up -d --build
docker compose logs migrator
docker compose logs web
```

The first web startup creates a random PostgreSQL password in a private Docker volume and one local bootstrap account. Its one-time password appears in the web logs. Open `http://localhost:8080/setup` and sign in as `admin`. Enter your real work email and a new password for the Owner account; the temporary `admin` login stops working when you save it. Then scan the authenticator QR code (or enter its key manually), verify a six-digit code, and save the recovery codes. Connect Microsoft 365 later from setup when you are ready. `GET /healthz` checks the web host's PostgreSQL connection.

To use a public hostname, set `PUBLIC_DOMAIN` in `.env`, point its DNS to this host, and allow inbound TCP 80 and 443. Caddy obtains and renews the HTTPS certificate. `.env.example` contains optional overrides; do not put a real private key or password in it. Compose applies EF Core migrations through its migrator service before starting the web and worker processes.

Published images are `ghcr.io/vystartasv/m365-orchestrator-web` and `ghcr.io/vystartasv/m365-orchestrator-worker` for `linux/amd64` and `linux/arm64`. To update an installed stack, set `M365_IMAGE_TAG` in `.env` to a release tag (or `latest`), then run `docker compose pull && docker compose up -d`. To build from a checkout, use `docker compose up -d --build`. The release workflow runs the full test suite before publishing versioned images.

For an existing app certificate, mount its PFX, passphrase, and active-slot marker under `secrets/entra/`; the application detects those files as an advanced override. Keep that directory private. The package and certificate files, PostgreSQL credential, and Data Protection key ring use separate persistent Docker volumes.

### Rotate certificates

Open `/admin/settings`, generate the secondary certificate, upload its public `.cer` file to Entra, then activate the secondary slot. Activation tests token acquisition with the candidate certificate before switching the shared slot marker. Once verified, retire the old primary certificate in the UI. Keep the selected slot's files stable during use.

### Evaluation mode

Set `DEMO_MODE=true` to show an evaluation banner and mark newly connected tenants for cleanup after `DEMO_TTL_HOURS` (default 24). Demo tenants have a workspace cap (`DEMO_TENANT_WORKSPACE_LIMIT`, default 10) and an hourly write/job cap (`DEMO_HOURLY_JOB_LIMIT`, default 60). Expired demo workspaces, jobs, and related audit rows are removed by the worker; the tenant record is suspended.

### Backups

Initialize an off-host restic repository, set `BACKUP_REPOSITORY`, and place its encryption passphrase in `secrets/restic_password`. If the repository requires credentials, add them to `secrets/backup.env`. Run `docker compose --profile backup up -d --build`. The sidecar takes a consistent PostgreSQL dump and backs it up with the content-addressed package volume daily. The app certificates and data-protection keys have separate lifecycles.

To test a restore, list snapshots with `docker compose --profile backup exec backup restic snapshots`. Restore the chosen snapshot to a staging directory with `restic restore <snapshot-id> --target <staging-directory>` using the configured repository and passphrase. Restore `backup/m365.dump` into a fresh PostgreSQL database with `pg_restore --exit-on-error`, and copy the recovered `data/sppkg_store/` into a separate package volume. Verify the tenant and manifest records and a package SHA-256 before pointing a recovery deployment at those copies.

## Operate

- Open `/admin` for tenant operations. The Owner sees the fleet summary; assigned viewers can inspect their tenants, operators can run permitted actions, and approvers can approve within their assigned tenant scope. Connect Microsoft 365 in setup, then check the discovery job for the app catalog, permissions, and themes.
- Save a manifest and run **Plan** to inspect changes. Customer revisions require operator approval before reconciliation. A newer manifest revision supersedes any queued work for the old hash.
- Use **Baseline operations** to select tenants and preview a shared workspace template. Preparation creates pending manifests only; approve and reconcile each tenant through the existing workspace controls.
- Tenant details include a permissions and consent register that separates observed grants from workload requirements. Grant snapshots are from the last successful tenant health check. The Owner can also inspect SPFx package requests; these are not evidence of tenant grants.
- Use the Audit log date filter or select one tenant and a date range to download a tenant-scoped CSV export. The end time is exclusive.
- In `/admin`, upload the `.sppkg`, review the requested API permissions, and approve gated packages. The allowed Graph scope list in `/admin/settings` permits designated scopes at upload and deployment time. If the allowlist is empty, every Graph request requires approval. The gate controls orchestrator deployment. Tenant consent for the package's requested APIs is managed in Microsoft 365.
- The `client-portal` starter uses the branded Application Customizer in `m365-brand-header`. Build it with `cd m365-brand-header && npm ci && npm run build`, then upload `sharepoint/solution/m-365-brand-header.sppkg` in `/admin` and deploy it to the connected tenant's App Catalog before reconciling client portal requests.
- Assign an approved workspace to `canary` to enable a rollout. A tenant appears in its earliest assigned ring. The worker waits for that ring's jobs to finish and pauses before the next ring when failures exceed the configured threshold. Retry the failed deployments before retrying the rollout.
- Scheduled drift scans run daily. `Scheduler__AutoRemediate=true` enables reconciliation of approved manifests when drift is detected. An approved `archiveOnExpiry` policy moves the site to read-only at its review date. Existing `NoAccess` stays in effect.
- Webhooks require an exact HTTPS URL in the operator's `Notifications__AllowedWebhookUrls__N` setting. Include the same URL in the manifest. Delivery sends an idempotency key. Webhooks are retried as separate jobs.
- The Owner manages webhook/SMTP delivery, allowlists, and tenant governance from the admin workspace and `/admin/settings`. Notification settings are encrypted in PostgreSQL when marked secret and reload before each worker job.
- Tenant governance reports are available as HTML and PDF in the admin workspace.
- To set a SharePoint admin-center override for a documented vanity or multi-geo configuration, put the validated URL in the tenant's `metadata_json.spoAdminUrlOverride` and queue a health check.

The [manifest example](docs/m365-orchestrator-plans/02-DATA-MODEL-AND-MANIFEST-SCHEMA.md) includes optional settings and placeholder IDs. Substitute tenant-specific IDs and omit unused sections. New sites require a named owner. `TeamSite` creates a SharePoint team site without a Microsoft 365 group. Use `Unlock` explicitly when a locked site's content must be updated. Reconciliation adds and updates managed items and preserves user-authored page content and existing files. Existing drafts and checkouts block managed page changes.

Golden Site capture includes supported published modern pages, web parts, navigation, extensions, lists, and first-level folders. It omits files, drafts, text controls, and unsupported section layouts. Review the captured manifest and set its destination URL, alias, and owner before provisioning. If the requested site URL has a different template, optional collision resolution uses a stable manifest-specific suffix and the configured naming prefix.

The [API overview](docs/m365-orchestrator-plans/04-UI-AND-API-CONTRACT.md) lists the primary endpoints. Requests authenticate with the portal cookie. POST requests use the antiforgery cookie and `X-CSRF-TOKEN` returned by `GET /api/v1/session`. Package uploads send the raw bytes with content type `application/octet-stream`.

## Verify locally

```sh
dotnet build
dotnet test
```

Set `M365_TEST_POSTGRES` to a connection string for a disposable PostgreSQL database and `M365_TEST_REDIS` to a disposable Redis endpoint to enable integration tests. The PostgreSQL tests create and remove their own schemas. Certificate loading tests require an OS that supports ephemeral PKCS#12 private keys. Use the Linux deployment environment for those tests.

Live SharePoint verification requires an authorized test tenant. Use a disposable workspace and package to validate enrollment, catalog deployment, a dry run, two apply runs, and Golden Site capture. Teams app installation is outside the SharePoint workload. Additional providers register implementations of `IM365WorkloadProvider` and define how to validate their workspace targets and capture inputs. The capture endpoint accepts an optional `workloadType` and defaults to SharePoint.

## Live SharePoint acceptance pilot

Use an authorized non-production tenant with a disposable site alias and permission to write to its App Catalog. Set the tenant hostname and a test owner in the [pilot manifest](docs/sharepoint-pilot-manifest.json). Keep the final site URL and alias consistent. The manifest targets the pinned [PnP ALM test package](https://github.com/pnp/pnpcore/blob/94ad1ce2ca81f121874fee2f2ab0092b901aee5a/src/sdk/PnP.Core.Admin.Test/TestAssets/pnp-alm-app.sppkg). Verify SHA-256 `c334ca391b9d0f36a285883fcc1491d200d0f0502b112b8966e2f45e266e32bc` before upload. The package manifest declares no API permission requests.

1. Complete sign-in and admin consent. Check the enrollment job, tenant identity, required grants, App Catalog URL, and theme discovery.
2. Upload and deploy the package. Verify its solution ID, version, and catalog deployment status in SharePoint. Check the deployment job and audit entries against that result.
3. Save and approve the pilot manifest. Verify the site URL is unused, run **Plan**, and verify the site remains absent. Save the job ID and its planned changes.
4. Apply once. Read the provisioned site, library, folder, package availability, and published page directly in SharePoint. Record the IDs of the managed resources and web part. Add a separate user-authored section to the pilot page and publish it.
5. Run **Plan** and apply the same revision again. Verify both report zero changes, managed resources retain their IDs without duplicates, and the user-authored section remains. Compare the applied and desired hashes. Check audit entries against both apply job IDs.
6. Capture the pilot as a Golden Site template. Compare its library, first-level folder, published page, and managed web part with the direct SharePoint readback. Confirm the source remains unchanged.
7. Restore an encrypted snapshot from the configured off-host repository into separate staging storage. Verify the pilot tenant and manifest records in the restored database and the package SHA-256 in the restored files.
