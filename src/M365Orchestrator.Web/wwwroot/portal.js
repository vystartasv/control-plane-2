const portal = document.querySelector("[data-portal]");
const byId = (id) => document.getElementById(id);
const control = (form, name) => form.elements.namedItem(name);
let operator = false;
let canOperateTenants = false;
let canApproveTenants = false;
const portfolio = () => operator || tenants.length > 1;
const formatDate = new Intl.DateTimeFormat(undefined, { dateStyle: "medium", timeStyle: "short" });
const retryable = new Set(["failed_terminal", "failed_retriable", "dead_letter"]);
const jobNames = {
    ONBOARD_TENANT: "Tenant health check",
    DEPLOY_PACKAGE: "Package deployment",
    RECONCILE_WORKSPACE: "Workspace reconciliation",
    DRIFT_SCAN: "Drift scan",
    ROLLOUT_RING: "Package rollout",
    CAPTURE_TEMPLATE: "Template capture",
    NOTIFY_WEBHOOK: "Webhook notification",
    NOTIFY_EMAIL: "Email notification"
};

let session;
let tenants = [];
let manifests = [];
let packages = [];
let currentManifest;
let currentLifecycle;
let currentPackage;
let packageAction;
let currentJob;
let captured;
let loadVersion = 0;

function element(tag, text, className) {
    const node = document.createElement(tag);
    if (text != null) node.textContent = text;
    if (className) node.className = className;
    return node;
}

function action(label, name, id, disabled = false) {
    const button = element("button", label, "small");
    button.type = "button";
    button.dataset.action = name;
    if (id) button.dataset.id = id;
    button.disabled = disabled;
    return button;
}

function actions(...buttons) {
    const container = element("div", null, "actions");
    container.append(...buttons);
    return container;
}

function label(value) {
    return String(value || "Unknown").replaceAll("_", " ").replace(/^./, (letter) => letter.toUpperCase());
}

function status(value) {
    const badge = element("span", label(value), "state");
    badge.dataset.state = value;
    return badge;
}

function date(value) {
    return value ? formatDate.format(new Date(value)) : "—";
}

function model(value) {
    return typeof value === "string" ? JSON.parse(value) : value;
}

function json(value) {
    return element("pre", JSON.stringify(value, null, 2));
}

function sharePointLink(value) {
    if (!value) return "—";
    try {
        const url = new URL(value);
        if (url.protocol === "https:" && url.hostname.endsWith(".sharepoint.com") && !url.username && !url.password) {
            const link = element("a", value);
            link.href = url.href;
            link.target = "_blank";
            link.rel = "noopener noreferrer";
            return link;
        }
    } catch {
        // Preserve the diagnostic text when the stored URL is malformed.
    }
    return value;
}

function recordList(fields) {
    const list = element("dl", null, "record-list");
    for (const [name, value] of fields) {
        const description = element("dd");
        description.append(value || "—");
        const entry = element("div");
        entry.append(element("dt", name), description);
        list.append(entry);
    }
    return list;
}

function disclosure(title, content) {
    const details = element("details", null, "record");
    details.append(element("summary", title), content);
    return details;
}

function table(title, headings, rows) {
    const scroll = element("div", null, "table-scroll");
    scroll.tabIndex = 0;
    scroll.setAttribute("role", "region");
    scroll.setAttribute("aria-label", title);
    const grid = element("table");
    const header = grid.createTHead().insertRow();
    for (const text of headings) {
        const cell = element("th", text);
        cell.scope = "col";
        header.append(cell);
    }
    const body = grid.createTBody();
    for (const row of rows) {
        const target = body.insertRow();
        for (const cell of row) target.insertCell().append(cell ?? "—");
    }
    scroll.append(grid);
    return scroll;
}

function render(id, entries, empty) {
    const panel = byId(id);
    panel.replaceChildren(...(entries.length ? entries : [element("p", empty, "empty")]));
}

function tenantName(tenant) {
    return tenant?.tenantName || tenant?.defaultDomain || tenant?.entraTenantId || "Unknown tenant";
}

function knownTenant(id) {
    return tenantName(tenants.find((tenant) => tenant.id === id));
}

function canOperateTenant(id) {
    return operator || tenants.find((tenant) => tenant.id === id)?.canOperate === true;
}

function canApproveTenant(id) {
    return operator || tenants.find((tenant) => tenant.id === id)?.canApprove === true;
}

function filterTenant() {
    return portfolio() ? byId("tenant-filter").value : tenants[0]?.id;
}

function renderTenants() {
    const selected = filterTenant();
    const visible = selected ? tenants.filter((tenant) => tenant.id === selected) : tenants;
    const records = visible.map((tenant) => {
        const active = tenant.consentStatus === "active";
        const entry = element("article", null, "tenant-record");
        const heading = element("div", null, "record-heading");
        heading.append(element("h3", tenantName(tenant)), status(tenant.consentStatus));
        const facts = recordList([
            ["SharePoint root", sharePointLink(tenant.spoRootUrl)],
            ["Admin center", sharePointLink(tenant.spoAdminUrl)],
            ["App Catalog", tenant.appCatalogUrl ? sharePointLink(tenant.appCatalogUrl) : "Unavailable"],
            ["Last health check", date(tenant.lastHealthCheckAt)]
        ]);
        entry.append(heading, facts);
        if (tenant.lastError) entry.append(element("p", tenant.lastError, "inline-error"));
        if (canOperateTenant(tenant.id)) entry.append(actions(
            action("Queue health check", "health", tenant.id, tenant.consentStatus === "suspended"),
            action("Queue drift scan", "drift", tenant.id, !active),
            action("Capture template", "capture", tenant.id, !active)
        ));
        if (active) {
            const report = element("a", "Download governance report", "button");
            report.href = `/api/v1/tenants/${encodeURIComponent(tenant.id)}/governance-report`;
            entry.append(report);
        }
        const access = element("div", null, "record-grid");
        for (const [title, value] of [["Discovered themes", tenant.discoveredThemesJson]]) {
            const data = model(value);
            const content = data && Object.keys(data).length ? json(data) : element("p", "None discovered.", "quiet");
            access.append(disclosure(title, content));
        }
        access.append(permissionRegister(tenant));
        entry.append(access);
        return entry;
    });
    render("tenant-results", records, operator || canViewTenants() ? "No assigned tenants are available."
        : session.isCustomerAdmin ? "Connect your Microsoft 365 tenant to discover its SharePoint settings."
            : "A customer administrator can connect this tenant.");
    const approverForm = byId("approvers-form");
    if (approverForm) {
        byId("approvers-editor").hidden = !session.isCustomerAdmin || tenants.length === 0;
        try { control(approverForm, "emails").value = (model(tenants[0]?.defaultApproversJson) || []).join("\n"); }
        catch { control(approverForm, "emails").value = ""; }
    }
    const connect = byId("connect-link");
    if (connect) {
        connect.hidden = !session.isCustomerAdmin;
        connect.textContent = visible.length ? "Renew Microsoft 365 consent" : "Connect Microsoft 365 tenant";
    }
}

function permissionRegister(tenant) {
    const details = element("details", null, "record");
    details.append(element("summary", "Permissions and consent"));
    const content = element("div");
    content.append(element("p", "Expand to review recorded tenant grants, workload requirements, and package requests separately.", "quiet"));
    details.append(content);
    let loaded = false;
    details.addEventListener("toggle", async () => {
        if (!details.open || loaded) return;
        loaded = true;
        content.append(element("p", "Loading permission register…", "quiet"));
        try {
            const register = await request(`/tenants/${encodeURIComponent(tenant.id)}/permission-register`);
            content.replaceChildren(recordList([
                ["Consent status", label(register.consentStatus)],
                ["Last consent", date(register.lastConsentAt)],
                ["Grant observation", label(register.grantObservationStatus)],
                ["Grants observed as of", date(register.grantsAsOf)]
            ]));
            const grantsHeading = element("h4", "Observed tenant grants");
            content.append(grantsHeading);
            if (register.grantObservationStatus !== "observed")
                content.append(element("p", register.grantObservationStatus === "invalid"
                    ? "Stored grant data could not be read." : "No grant snapshot is available yet. Run tenant onboarding or a health check to refresh it.", "quiet"));
            else if (register.observedGrants.length)
                content.append(table("Observed tenant grants", ["Resource", "Permission"], register.observedGrants
                    .map((grant) => [grant.resource, grant.scope])));
            else content.append(element("p", "No application grants were recorded in this observation.", "quiet"));

            const requiredHeading = element("h4", "Required by enabled workloads");
            content.append(requiredHeading);
            for (const workload of register.requiredPermissionsByWorkload) {
                const group = element("details", null, "record");
                group.append(element("summary", `${label(workload.workloadType)} requirements`),
                    element("p", workload.feature, "quiet"));
                const list = element("ul");
                workload.permissions.forEach((permission) => list.append(element("li", permission)));
                group.append(list);
                content.append(group);
            }

            const packageHeading = element("h4", "SPFx package permission requests");
            content.append(packageHeading);
            if (!register.packageRequestCatalogAvailable) {
                content.append(element("p", "The package request catalog is available to the Owner. Package requests are separate from grants observed in this tenant.", "quiet"));
            } else if (!register.packagePermissionRequests.length) {
                content.append(element("p", "Package requests are not evidence of grants in this tenant.", "quiet"));
                content.append(element("p", "No package permission requests are recorded.", "quiet"));
            } else {
                content.append(element("p", "Package requests are not evidence of grants in this tenant.", "quiet"));
                for (const packageRequest of register.packagePermissionRequests) {
                    const group = element("details", null, "record");
                    group.append(element("summary", `${packageRequest.name} ${packageRequest.version}`),
                        element("p", packageRequest.approvedAt ? `Package permissions approved ${date(packageRequest.approvedAt)}.` : "Package permissions are not approved.", "quiet"));
                    const list = element("ul");
                    packageRequest.permissions.forEach((permission) => list.append(element("li",
                        `${permission.resource || "Resource"}: ${permission.scope || "Permission"}`)));
                    group.append(list);
                    content.append(group);
                }
            }
        } catch (error) {
            loaded = false;
            content.replaceChildren(element("p", error.message || "The permission register could not be loaded.", "inline-error"));
        }
    });
    return details;
}

function fillTenantSelects() {
    const preferred = filterTenant();
    for (const select of portal.querySelectorAll(".tenant-select")) {
        const value = select.value || preferred;
        const scoped = ["manifest-form", "capture-form"].includes(select.closest("form")?.id)
            ? tenants.filter((tenant) => canOperateTenant(tenant.id)) : tenants;
        const available = scoped.filter((tenant) => select.hasAttribute("data-include-inactive") || tenant.consentStatus === "active");
        select.replaceChildren(...available.map((tenant) => new Option(tenantName(tenant), tenant.id)));
        if (available.some((tenant) => tenant.id === value)) select.value = value;
    }
    const auditTenant = byId("audit-tenant-filter");
    if (auditTenant) {
        const value = auditTenant.value || preferred || "";
        auditTenant.replaceChildren(new Option("All visible tenants", ""),
            ...tenants.map((tenant) => new Option(tenantName(tenant), tenant.id)));
        if (tenants.some((tenant) => tenant.id === value)) auditTenant.value = value;
        updateAuditExportLink();
    }
    const hasActive = tenants.some((tenant) => tenant.consentStatus === "active" && canOperateTenant(tenant.id));
    const newManifest = portal.querySelector('[data-action="new-manifest"]');
    if (newManifest) {
        newManifest.hidden = !canOperateTenants;
        newManifest.disabled = !canOperateTenants || !hasActive;
    }
    const manifestSubmit = byId("manifest-form").querySelector('[type="submit"]');
    if (manifestSubmit) manifestSubmit.disabled = !canOperateTenants || !hasActive;
    byId("manifest-editor").hidden = !canOperateTenants;
    byId("lifecycle-editor").hidden = !canOperateTenants;
    byId("capture-editor").hidden = !canOperateTenants;
    const upload = byId("upload-form");
    if (upload) upload.querySelector('[type="submit"]').disabled = tenants.length === 0;
}

function auditDateRange() {
    const fromValue = byId("audit-from")?.value || "";
    const toValue = byId("audit-to")?.value || "";
    if (!fromValue && !toValue) return { from: null, to: null };
    if (!fromValue || !toValue) return { error: "Enter both audit date and time values." };
    const start = new Date(fromValue);
    const end = new Date(toValue);
    if (!Number.isFinite(start.getTime()) || !Number.isFinite(end.getTime()) || start >= end)
        return { error: "The audit end time must be later than the start time." };
    return { from: start.toISOString(), to: end.toISOString() };
}

function updateAuditExportLink() {
    const link = byId("audit-export-link");
    if (!link) return;
    const range = auditDateRange();
    const tenantId = byId("audit-tenant-filter")?.value;
    link.hidden = Boolean(range.error || !range.from || !range.to || !tenantId);
    if (!link.hidden) link.href = `/api/v1/tenants/${encodeURIComponent(tenantId)}/audit-export.csv?from=${encodeURIComponent(range.from)}&to=${encodeURIComponent(range.to)}`;
}

function renderWorkspaces() {
    const rows = manifests.map((manifest) => {
        const active = tenants.some((tenant) => tenant.id === manifest.tenantId && tenant.consentStatus === "active");
        const rowActions = [];
        if (canOperateTenant(manifest.tenantId)) rowActions.push(action("Edit", "edit", manifest.id),
            action("Plan", "plan", manifest.id, !active),
            action("Reconcile", "reconcile", manifest.id, !active || manifest.approvalStatus !== "approved"),
            action("Lifecycle", "lifecycle", manifest.id));
        if (canOperateTenant(manifest.tenantId) && manifest.approvalStatus === "approved")
            rowActions.push(action("Attest", "attest", manifest.id, manifest.lifecycleState === "archived"));
        if (canApproveTenant(manifest.tenantId) && manifest.approvalStatus === "pending_approval")
            rowActions.push(action("Approve", "approve-manifest", manifest.id), action("Reject", "reject-manifest", manifest.id));
        const row = [
            recordTitle(manifest.resourceAlias, sharePointLink(manifest.targetResourceUri)),
            ...(portfolio() ? [knownTenant(manifest.tenantId)] : []),
            status(manifest.approvalStatus), status(manifest.lastDriftStatus), label(manifest.ring),
            recordTitle(label(manifest.lifecycleState), manifest.reviewDueAt ? "Review " + date(manifest.reviewDueAt) : null)
        ];
        if (canOperateTenants || canApproveTenants || operator) row.push(rowActions.length ? actions(...rowActions) : "—");
        return row;
    });
    render("workspace-results", rows.length ? [table("Workspace manifests", [
        "Workspace", ...(portfolio() ? ["Tenant"] : []), "Approval", "Drift", "Ring", "Lifecycle", ...(canOperateTenants || canApproveTenants || operator ? ["Actions"] : [])
    ], rows)] : [], "No workspace manifests in this view. Create a manifest or capture an existing site.");
}

function canViewTenants() {
    return Boolean(session?.canViewTenants);
}

function recordTitle(title, detail) {
    const container = element("div", null, "table-title");
    container.append(element("strong", title));
    if (detail) {
        const secondary = element("div", null, "table-title-meta");
        secondary.append(detail);
        container.append(secondary);
    }
    return container;
}

function renderPackages() {
    const rows = packages.map((entry) => {
        const pending = entry.requiresApproval && !entry.approvedAt;
        const permissions = model(entry.permissionRequestsJson) || [];
        const permissionList = element("ul", null, "permissions");
        for (const permission of permissions) {
            permissionList.append(element("li", [
                permission.Resource ?? permission.resource, permission.Scope ?? permission.scope ?? permission.AppId ?? permission.appId
            ].filter(Boolean).join(" · ")));
        }
        const metadata = element("div");
        metadata.append(recordList([["Solution ID", entry.solutionId], ["SHA-256", entry.sha256],
            ["Approved", date(entry.approvedAt)]]), permissions.length ? permissionList : element("p", "No API permissions declared.", "quiet"));
        const detail = disclosure("Inspect package", metadata);
        return [
            recordTitle(entry.name, detail),
            entry.version,
            status(pending ? "pending_approval" : entry.approvedAt ? "approved" : "ready"),
            actions(action("Review permissions", "package-approve", entry.id, !pending || tenants.length === 0),
                action("Deploy", "package-deploy", entry.id, pending || !tenants.some((tenant) => tenant.consentStatus === "active")),
                action("Roll out", "package-rollout", entry.id, pending))
        ];
    });
    render("package-results", rows.length ? [table("SPFx packages", ["Package", "Version", "Permission review", "Actions"], rows)] : [],
        "No SPFx packages have been uploaded.");
}

function renderJobs(jobs) {
    const rows = jobs.map((job) => [
        recordTitle(jobNames[job.jobType] || label(job.jobType), label(job.mode)),
        ...(portfolio() ? [knownTenant(job.tenantId)] : []), status(job.status), String(job.attempts), date(job.createdAt),
        actions(action("View result", "job", job.id),
        ...(canOperateTenant(job.tenantId) && retryable.has(job.status) ? [action("Retry", "retry", job.id)] : []))
    ]);
    render("job-results", rows.length ? [table("Jobs", [
        "Job", ...(portfolio() ? ["Tenant"] : []), "Status", "Attempts", "Queued", "Actions"
    ], rows)] : [], "No jobs match the current filters.");
}

function renderAudit(logs, id = "audit-results") {
    const rows = logs.map((log) => [
        date(log.createdAt), label(log.step), label(log.action),
        recordTitle(label(log.actorType), log.actorId),
        log.targetRef || "—", log.spRequestGuid || "—",
        disclosure("Details", recordList([
            ["Tenant", knownTenant(log.tenantId)], ["Job ID", log.jobId],
            ["Diff", json(model(log.diffJson))]
        ]))
    ]);
    render(id, rows.length ? [table("Audit events", [
        "Time", "Step", "Action", "Actor", "Target", "SharePoint request ID", "Details"
    ], rows)] : [], "No audit events in this view.");
}

async function request(path, { method = "GET", body, contentType = "application/json" } = {}) {
    const headers = { Accept: "application/json" };
    if (method !== "GET" && method !== "HEAD") headers["X-CSRF-TOKEN"] = session.requestToken;
    if (body !== undefined) headers["Content-Type"] = contentType;
    const response = await fetch("/api/v1" + path, {
        method, headers, body: body !== undefined && contentType === "application/json" ? JSON.stringify(body) : body,
        cache: "no-store"
    });
    const data = response.headers.get("content-type")?.includes("json") ? await response.json() : null;
    if (!response.ok) {
        if (response.status === 401) throw new Error("Your session expired. Reload the page to sign in again.");
        if (response.status === 403) throw new Error("Your account does not have permission for this action.");
        if (response.status === 404) throw new Error("The record is no longer available. Refresh and try again.");
        throw new Error(data?.errors?.join(" ") || data?.error || data?.title || "The request failed. Try again.");
    }
    return data;
}

function post(path, body) {
    return request(path, { method: "POST", body });
}

function notice(message, isError = false) {
    const current = byId(isError ? "portal-error" : "portal-status");
    const other = byId(isError ? "portal-status" : "portal-error");
    other.hidden = true;
    current.textContent = message;
    current.hidden = !message;
}

async function load() {
    const version = ++loadVersion;
    const pending = [...portal.querySelectorAll("[aria-busy]")];
    for (const panel of pending) panel.setAttribute("aria-busy", "true");
    try {
        session ??= await request("/session");
        operator = Boolean(session.isOperator);
        canOperateTenants = Boolean(session.canOperateTenants || operator);
        canApproveTenants = Boolean(session.canApproveTenants || operator);
        for (const section of portal.querySelectorAll("[data-owner-only]")) section.hidden = !operator;
        const available = await request("/tenants");
        if (version !== loadVersion) return;
        tenants = available;
        const filter = byId("tenant-filter");
        if (filter) {
            const selected = filter.value;
            filter.replaceChildren(new Option("All tenants", ""), ...tenants.map((tenant) => new Option(tenantName(tenant), tenant.id)));
            if (tenants.some((tenant) => tenant.id === selected)) filter.value = selected;
            filter.closest(".scope-field").hidden = !portfolio();
        }
        renderTenants();
        fillTenantSelects();
        const tenantId = filterTenant();
        const scopeQuery = new URLSearchParams(tenantId ? { tenantId } : {});
        const jobQuery = new URLSearchParams(scopeQuery);
        const auditTenantId = byId("audit-tenant-filter")?.value || tenantId;
        const auditQuery = new URLSearchParams(auditTenantId ? { tenantId: auditTenantId } : {});
        const range = auditDateRange();
        if (range.error) throw new Error(range.error);
        if (range.from && range.to) {
            auditQuery.set("from", range.from);
            auditQuery.set("to", range.to);
        }
        const selectedStatus = byId("job-filter").value;
        if (selectedStatus) jobQuery.set("status", selectedStatus);
        const emptyCustomer = !operator && tenants.length === 0;
        const [workspaceList, jobs, logs, packageList] = await Promise.all([
            emptyCustomer ? [] : request("/manifests?" + scopeQuery),
            emptyCustomer ? [] : request("/jobs?" + jobQuery),
            emptyCustomer ? [] : request("/audit-logs?" + auditQuery),
            operator ? request("/packages") : []
        ]);
        if (version !== loadVersion) return;
        manifests = workspaceList;
        packages = packageList;
        renderWorkspaces();
        renderJobs(jobs);
        renderAudit(logs);
        if (operator) renderPackages();
    } catch (error) {
        if (version === loadVersion) {
            for (const panel of pending) {
                const empty = panel.querySelector(".empty");
                if (empty?.textContent.startsWith("Loading")) empty.textContent = "Unable to load. Use Refresh data to try again.";
            }
        }
        throw error;
    } finally {
        if (version === loadVersion) {
            for (const panel of pending) panel.setAttribute("aria-busy", "false");
        }
    }
}

function showEditor(section, field) {
    section.hidden = false;
    section.open = true;
    section.scrollIntoView({ block: "nearest" });
    field?.focus({ preventScroll: true });
}

function editManifest(manifest, template, tenantId) {
    const form = byId("manifest-form");
    currentManifest = manifest;
    const select = control(form, "tenantId");
    select.toggleAttribute("data-include-inactive", Boolean(manifest));
    fillTenantSelects();
    select.value = manifest?.tenantId ?? tenantId ?? filterTenant() ?? select.value;
    if (!select.value && select.options.length) select.selectedIndex = 0;
    const ring = control(form, "ring");
    if (ring) ring.value = manifest?.ring ?? "wave_1";
    const tenant = tenants.find((entry) => entry.id === control(form, "tenantId").value);
    const initial = {
        schemaVersion: "1.0", workloadType: "sharepoint",
        siteUrl: (tenant?.spoRootUrl?.replace(/\/$/, "") || "https://contoso.sharepoint.com") + "/sites/project",
        siteAlias: "project", title: "Project workspace", template: "CommunicationSite", lcid: 1033,
        theme: { mode: "inherit" }
    };
    const editor = byId("manifest-json");
    editor.value = JSON.stringify(manifest ? model(manifest.manifestJson) : template ?? initial, null, 2);
    editor.dataset.saved = editor.value;
    showApproval();
    showEditor(byId("manifest-editor"), editor);
}

function showApproval() {
    const editor = byId("manifest-json");
    const form = byId("manifest-form");
    form.querySelector('[type="submit"]').disabled = !tenants.some((tenant) =>
        tenant.id === control(form, "tenantId").value && tenant.consentStatus === "active");
    const changed = editor.value !== editor.dataset.saved || control(form, "tenantId").value !== currentManifest?.tenantId
        || control(form, "ring")?.value !== currentManifest?.ring;
    for (const button of byId("manifest-form").querySelectorAll("[data-action$='-manifest']")) {
        button.hidden = !currentManifest || currentManifest.approvalStatus !== "pending_approval";
        button.disabled = changed;
    }
}

function editLifecycle(manifest) {
    currentLifecycle = manifest;
    const form = byId("lifecycle-form");
    const config = model(manifest.manifestJson)?.lifecycle || {};
    control(form, "lockState").value = config.lockState || "Unlock";
    control(form, "reviewDueAt").value = config.reviewDueAt ? new Date(config.reviewDueAt).toISOString().slice(0, 19) : "";
    control(form, "archiveOnExpiry").checked = config.archiveOnExpiry === true;
    byId("lifecycle-target").replaceChildren("Workspace ", sharePointLink(manifest.targetResourceUri));
    showEditor(byId("lifecycle-editor"), control(form, "lockState"));
}

function editPackage(entry, name) {
    const form = byId("package-form");
    currentPackage = entry;
    packageAction = name;
    const rollout = name === "package-rollout";
    const approval = name === "package-approve";
    const select = control(form, "tenantId");
    select.toggleAttribute("data-include-inactive", approval);
    fillTenantSelects();
    select.disabled = rollout;
    select.required = !rollout;
    byId("package-tenant-label").hidden = rollout;
    byId("rollout-threshold-label").hidden = !rollout;
    byId("rollout-description").hidden = !rollout;
    const summary = byId("package-editor").querySelector("summary");
    summary.textContent = approval ? "Approve package permissions" : rollout ? "Start staged rollout" : "Deploy to a tenant";
    const permissions = model(entry.permissionRequestsJson) || [];
    const scopes = permissions.map((item) => item.Scope ?? item.scope ?? item.AppId ?? item.appId).filter(Boolean).join(", ");
    byId("package-target").textContent = approval
        ? entry.name + " · " + entry.version + (scopes ? " requests " + scopes : " requires operator approval.")
        : entry.name + " · " + entry.version;
    byId("package-submit").textContent = approval ? "Approve permissions" : rollout ? "Queue rollout" : "Queue deployment";
    showEditor(byId("package-editor"), rollout ? control(form, "threshold") : select);
}

async function showJob(id, focus = false) {
    currentJob = id;
    const [job, logs] = await Promise.all([request("/jobs/" + id), request("/audit-logs?jobId=" + id)]);
    if (currentJob !== id) return;
    const result = model(job.resultJson);
    const detail = byId("job-detail");
    const heading = element("h3", jobNames[job.jobType] || label(job.jobType));
    heading.tabIndex = -1;
    detail.className = "job-detail";
    detail.replaceChildren(heading, recordList([
        ["Job ID", job.id], ["Status", status(job.status)], ["Mode", label(job.mode)], ["Attempts", String(job.attempts)]
    ]));
    if (job.lastError) detail.append(element("p", job.lastError, "inline-error"));
    const changes = result?.Changes ?? result?.changes ?? (Array.isArray(result) ? result : null);
    if (changes) {
        const rows = changes.map((change) => [
            label(change.Step ?? change.step), label(change.Action ?? change.action), change.Target ?? change.target,
            change.Diff || change.diff ? json(change.Diff ?? change.diff) : "—"
        ]);
        detail.append(rows.length ? table("Plan or apply changes", ["Step", "Action", "Target", "Diff"], rows)
            : element("p", "The job reported no changes.", "empty"));
    } else if (result) {
        if (job.jobType === "CAPTURE_TEMPLATE" && result.siteUrl) {
            captured = { spec: result, tenant: job.tenantId };
            detail.append(action("Use captured manifest", "use-capture"));
        }
        detail.append(disclosure("Result JSON", json(result)));
    } else {
        detail.append(element("p", "No result is available yet.", "quiet"));
    }
    const audit = element("div");
    audit.id = "job-audit";
    detail.append(element("h4", "Job audit events"), audit);
    renderAudit(logs, audit.id);
    if (focus) heading.focus();
}

function queued(result, activity) {
    return result?.id ? activity + " queued. See Jobs for progress." : activity + " queued.";
}

async function run(button, task, refresh = true) {
    if (button) button.disabled = true;
    notice("");
    let succeeded = false;
    try {
        const result = await task();
        succeeded = true;
        if (result) notice(result);
        if (refresh) {
            await load();
            if (currentJob) await showJob(currentJob);
        }
    } catch (error) {
        notice((succeeded && refresh ? "The action completed, but data could not refresh. " : "") + error.message, true);
    } finally {
        if (button?.isConnected) button.disabled = false;
        showApproval();
    }
}

async function click(button, name, id) {
    const manifest = manifests.find((item) => item.id === id);
    const pkg = packages.find((item) => item.id === id);
    switch (name) {
        case "refresh":
            await run(button, async () => {
                await load();
                if (currentJob) await showJob(currentJob);
                return "Portal data refreshed.";
            }, false);
            break;
        case "new-manifest": editManifest(); break;
        case "edit": editManifest(manifest); break;
        case "lifecycle": editLifecycle(manifest); break;
        case "capture": {
            const form = byId("capture-form");
            control(form, "tenantId").value = id;
            showEditor(byId("capture-editor"), control(form, "siteUrl"));
            break;
        }
        case "use-capture": editManifest(null, captured.spec, captured.tenant); break;
        case "package-approve":
        case "package-deploy":
        case "package-rollout":
            editPackage(pkg, name);
            break;
        case "plan":
        case "reconcile":
            await run(button, async () => queued(await post("/manifests/" + id + "/" + name), name === "plan" ? "Workspace plan" : "Reconciliation"));
            break;
        case "attest":
            await run(button, async () => queued(await post("/manifests/" + id + "/attest"), "Owner attestation"));
            break;
        case "approve-manifest":
        case "reject-manifest":
            currentManifest = manifest;
            await run(button, async () => {
                const approve = name === "approve-manifest";
                currentManifest = await post("/manifests/" + currentManifest.id + "/approval",
                    { desiredHash: currentManifest.desiredHash, approve });
                return approve ? "Manifest revision approved." : "Manifest revision rejected.";
            });
            break;
        case "health":
        case "drift":
            await run(button, async () => {
                const result = await post("/tenants/" + id + "/" + (name === "health" ? "health-check" : "drift-scan"));
                if (name === "drift" && !result.jobs?.length) return "No approved workspaces were available to scan.";
                return queued(result, name === "health" ? "Health check" : "Drift scan");
            });
            break;
        case "job": await run(button, () => showJob(id, true), false); break;
        case "retry": await run(button, async () => queued(await post("/jobs/" + id + "/retry"), "Job retry")); break;
    }
}

const submissions = {
    "approvers-form": async (form) => {
        const emails = control(form, "emails").value.split(/\r?\n/).map(value => value.trim()).filter(Boolean);
        await request("/tenants/" + encodeURIComponent(tenants[0].id) + "/approvers", { method: "PUT", body: { emails } });
        return "Workspace request approvers saved.";
    },
    "manifest-form": async (form) => {
        let spec;
        try { spec = JSON.parse(control(form, "spec").value); }
        catch { throw new Error("Enter valid manifest JSON before saving."); }
        const saved = await post("/manifests", { tenantId: control(form, "tenantId").value,
            spec, ring: control(form, "ring")?.value });
        editManifest(saved);
        return saved.approvalStatus === "pending_approval" ? "Manifest submitted for approval." : "Manifest saved.";
    },
    "lifecycle-form": async (form) => {
        const review = control(form, "reviewDueAt").value;
        const saved = await post("/manifests/" + currentLifecycle.id + "/lifecycle", {
            lockState: control(form, "lockState").value,
            reviewDueAt: review ? new Date(review + "Z").toISOString() : null,
            archiveOnExpiry: control(form, "archiveOnExpiry").checked
        });
        byId("lifecycle-editor").open = false;
        return saved.approvalStatus === "pending_approval" ? "Lifecycle changes submitted for approval." : "Lifecycle settings saved. Reconcile the workspace to apply them.";
    },
    "capture-form": async (form) => queued(await post("/tenants/" + control(form, "tenantId").value + "/capture",
        { siteUrl: control(form, "siteUrl").value }), "Template capture"),
    "upload-form": async (form) => {
        const file = control(form, "package").files[0];
        if (!file || !file.name.toLowerCase().endsWith(".sppkg")) throw new Error("Choose a .sppkg file.");
        await request("/packages?tenantId=" + control(form, "tenantId").value,
            { method: "POST", body: file, contentType: "application/octet-stream" });
        control(form, "package").value = "";
        return "Package uploaded. Inspect its permissions before deployment.";
    },
    "package-form": async (form) => {
        let result;
        if (packageAction === "package-rollout") {
            result = queued(await post("/rollouts", { packageId: currentPackage.id,
                failureThreshold: Number(control(form, "threshold").value) / 100 }), "Package rollout");
        } else {
            const approval = packageAction === "package-approve";
            const response = await post("/packages/" + currentPackage.id + (approval ? "/approve" : "/deploy"),
                { tenantId: control(form, "tenantId").value });
            result = approval ? "Package permissions approved." : queued(response, "Package deployment");
        }
        byId("package-editor").open = false;
        return result;
    }
};

if (portal) {
    portal.addEventListener("click", (event) => {
        const button = event.target.closest("button[data-action]");
        if (button) void click(button, button.dataset.action, button.dataset.id);
    });
    portal.addEventListener("submit", (event) => {
        const submit = submissions[event.target.id];
        if (!submit) return;
        event.preventDefault();
        void run(event.submitter, () => submit(event.target));
    });
    byId("manifest-json").addEventListener("input", showApproval);
    byId("manifest-form").addEventListener("change", showApproval);
    byId("job-filter").addEventListener("change", () => void run(null, load, false));
    byId("audit-filter-form")?.addEventListener("submit", (event) => {
        event.preventDefault();
        const range = auditDateRange();
        if (range.error) {
            notice(range.error, true);
            return;
        }
        void run(event.submitter, load, false);
    });
    byId("audit-tenant-filter")?.addEventListener("change", () => {
        updateAuditExportLink();
        void run(null, load, false);
    });
    for (const input of [byId("audit-from"), byId("audit-to")])
        input?.addEventListener("input", updateAuditExportLink);
    byId("tenant-filter")?.addEventListener("change", () => {
        currentJob = null;
        byId("job-detail").replaceChildren();
        void run(null, load, false);
    });
    void run(null, load, false);
}
