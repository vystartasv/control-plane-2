# 01 — Microsoft Entra ID, Permissions & Certificate Authentication Spec

## 1. Multi-Tenant Entra ID App Registration
Register **one** multi-tenant application in your home Microsoft Entra ID tenant:

* **Supported account types (`signInAudience`)**: `AzureADMultipleOrgs` (Accounts in any organizational directory).
* **Publisher Verification**: Complete **Microsoft AI Cloud Partner Program (MPN) Publisher Verification** on the app registration before onboarding external customer tenants so customer admins are not blocked by unverified-publisher consent restrictions.
* **Credentials**:
  * Upload **Primary X.509 certificate (`.cer`)** and, during rotation windows, **Secondary X.509 certificate (`.cer`)**.
  * **Do not use client secrets** for SharePoint app-only access; SharePoint Online requires certificate-based client assertions for app-only tokens.
* **Redirect URIs**:
  * `https://<HOST>/signin-oidc` (OIDC sign-in for Customer Admins and Operators)
  * `https://<HOST>/auth/consent/callback` (Entra v2.0 `/adminconsent` landing endpoint)

---

## 2. Required API Permissions (Application Permissions)

### Phase 1: SharePoint Online Core (Required Now)
1. **Office 365 SharePoint Online (`00000003-0000-0ff1-ce00-000000000000`)**:
   * **`Sites.FullControl.All`** (Application): Required for creating/managing site collections, configuring site settings/locks/hub joins, applying tenant or site-scoped themes, reconciling modern pages/web parts/extensions, and site-level operations.
   * **`SharePointTenantSettings.ReadWrite.All`** (Application): **Mandatory** for app-only write operations to the Tenant App Catalog (`Apps for SharePoint` library) and tenant-wide extension/tenant settings management. Both `Sites.FullControl.All` and `SharePointTenantSettings.ReadWrite.All` must be requested and verified during tenant onboarding.
2. **Microsoft Graph (`00000003-0000-0000-c000-000000000000`)**:
   * **`Sites.FullControl.All`** (Application): Used for Graph site/drive discovery and metadata operations.
   * **`Directory.Read.All`** (Application): Used to resolve organization metadata, Entra security/M365 group object IDs, and user/owner identities during permission and owner reconciliation.

### Phase 2+: Incremental Workload Scopes (Optional Future Expansion)
Because Entra ID supports incremental admin consent on the same multi-tenant `client_id`, additional workloads can add scopes cleanly later:
* **Teams / Groups**: `Group.ReadWrite.All`, `Team.Create`, `TeamsAppInstallation.ReadWriteForTeam.All`
* **Exchange**: `Exchange.ManageAsApp`
* **Purview / Information Protection**: `InformationProtectionPolicy.Read.All`

Store discovered Service Principal `appRoleAssignments` in `tenants.granted_scopes_json` so the portal and worker always reflect consented capabilities per tenant.

---

## 3. Customer Onboarding & `/adminconsent` Flow
1. Customer M365 Admin clicks **Connect Microsoft 365 Tenant** in `/onboarding`.
2. System creates a cryptographic `state` nonce with expiration and redirects to:
   ```text
   https://login.microsoftonline.com/organizations/v2.0/adminconsent
     ?client_id={ENTRA_CLIENT_ID}
     &redirect_uri=https%3A%2F%2F{HOST}%2Fauth%2Fconsent%2Fcallback
     &state={NONCE}
   ```
3. Entra redirects back to `/auth/consent/callback` with `tenant`, `admin_consent` (`"True"`), and optional `error` / `error_description`.
4. Callback validates `state`, verifies `admin_consent == "True"`, upserts the `tenants` record, and enqueues `ONBOARD_TENANT`.

---

## 4. Multi-Geo, Vanity Domain & Theme Discovery
1. Acquire Graph app-only token (`https://graph.microsoft.com/.default`) for `{customerTenantId}`.
2. Query `GET https://graph.microsoft.com/v1.0/sites/root` to obtain authoritative `spo_root_url`, and derive `spo_admin_url` by inserting `-admin` before `.sharepoint.` on the root host (supporting explicit override if a custom vanity/multi-geo topology requires it).
3. Query `GET https://graph.microsoft.com/v1.0/servicePrincipals(appId='{ENTRA_CLIENT_ID}')/appRoleAssignments` to populate `granted_scopes_json` and verify `Sites.FullControl.All` and `SharePointTenantSettings.ReadWrite.All`.
4. Probe SharePoint connectivity, ensure Tenant App Catalog exists (`ITenantAppManager.EnsureTenantAppCatalogAsync()`), and query existing SPO tenant themes (`GetTenantThemesAsync()`) to populate `tenants.discovered_themes_json`.
5. If a tenant blocks app-only access due to `DisableCustomAppAuthentication`, set `consent_status = 'auth_error'` with clear remediation instructions for the customer's SharePoint Admin.

---

## 5. Linux X.509 Certificate Loading & Zero-Downtime Rotation
In Linux Docker containers, **do not depend on OS certificate stores**. Load certificates directly into memory from read-only Docker secret mounts:

* **Mounts**:
  * `/run/secrets/entra_cert_primary.pfx` + `/run/secrets/entra_cert_primary_pass`
  * Optional `/run/secrets/entra_cert_secondary.pfx` + `/run/secrets/entra_cert_secondary_pass`
* **Loading in .NET 10**:
  * Use `X509CertificateLoader.LoadPkcs12FromFile(path, password, X509KeyStorageFlags.EphemeralKeySet)` so private keys remain in memory and are not written to OS certificate stores.
* **Rotation Flow**:
  1. Upload new `.cer` to Entra App Registration alongside the existing `.cer`.
  2. Mount new `.pfx` as `entra_cert_secondary.pfx` and restart/reload containers.
  3. Switch `ActiveCertificateSlot = "Secondary"` and verify canary tenants.
  4. Promote new cert to `Primary`, remove old `.cer` from Entra ID, and retire old `.pfx`.

---

## 6. Authorization Policies
* **`CustomerAdmin`**: Authenticated Entra OIDC user; every query and mutation enforces `tenant.EntraTenantId == callerTid`.
* **`Operator`**: Authenticated Entra OIDC user in the operator home tenant whose `oid` or `groups` claim matches `OperatorAuth:AllowedObjectIds` or `OperatorAuth:AllowedGroupIds`.
