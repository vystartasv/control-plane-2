const form = document.getElementById("workspace-request-form");
if (form) {
    const status = document.getElementById("request-status");
    const templateSelect = form.elements.namedItem("templateId");
    const summary = document.getElementById("template-summary");
    const alias = form.elements.namedItem("alias");
    let templates = [];
    let existingAliases = [];
    let token;
    let availabilityTimer;
    let previewVersion = 0;
    const selectedTemplate = () => templates.find((item) => item.id === templateSelect.value);
    const preview = () => {
        clearTimeout(availabilityTimer);
        const version = ++previewVersion;
        const item = selectedTemplate();
        summary.textContent = item ? `${item.summary} ${item.requiresApproval ? "Requires operator approval." : "Reconciliation starts after submission."}` : "";
        const prefixValid = !item || alias.value.toLowerCase().startsWith(item.prefix.toLowerCase());
        const collision = existingAliases.some((value) => value.toLowerCase() === alias.value.toLowerCase());
        document.getElementById("alias-preview").textContent = !item ? "" : collision
            ? "This alias is already in use. Choose another alias."
            : prefixValid ? `Site alias: ${alias.value || item.prefix + "workspace"}` : `Alias must start with ${item.prefix}`;
        alias.placeholder = item ? `${item.prefix}workspace` : "workspace";
        if (!item || collision || !prefixValid || !/^[A-Za-z0-9_-]{1,120}$/.test(alias.value)) return;
        const previewText = document.getElementById("alias-preview");
        previewText.textContent = "Checking SharePoint for an existing site…";
        const resultAlias = alias.value;
        availabilityTimer = setTimeout(async () => {
            try {
                const tenantId = form.elements.namedItem("tenantId").value;
                const response = await fetch(`/api/v1/requests/alias/${encodeURIComponent(item.id)}/${encodeURIComponent(alias.value)}?tenantId=${encodeURIComponent(tenantId)}`, { credentials: "same-origin" });
                const result = await response.json();
                if (!response.ok) throw new Error(result.error || "SharePoint alias check failed.");
                if (version === previewVersion && item.id === templateSelect.value && alias.value === resultAlias)
                    previewText.textContent = result.exists ? "This SharePoint site alias already exists. Choose another alias." : `Available: ${alias.value}`;
            } catch {
                if (version === previewVersion) previewText.textContent = "Could not check SharePoint availability. Submission will still validate the alias.";
            }
        }, 350);
    };
    (async () => {
        try {
            const [contextResponse, tokenResponse] = await Promise.all([
                fetch("/api/v1/requests/context", { credentials: "same-origin" }),
                fetch("/api/v1/requests/token", { credentials: "same-origin" })
            ]);
            if (!contextResponse.ok || !tokenResponse.ok) throw new Error("Connect and finish onboarding for this tenant before submitting a workspace request.");
            const context = await contextResponse.json();
            const requestedTenant = new URLSearchParams(window.location.search).get("tenant");
            if (requestedTenant && requestedTenant.toLowerCase() !== context.tenant.entraTenantId.toLowerCase())
                throw new Error("This request link is for a different organization. Open the request page from your organization's SharePoint admin center.");
            token = (await tokenResponse.json()).requestToken;
            templates = context.templates;
            existingAliases = context.existingAliases;
            form.elements.namedItem("tenantId").value = context.tenant.id;
            templateSelect.replaceChildren(...templates.map((item) => new Option(item.name, item.id)));
            const themeSelect = form.elements.namedItem("theme");
            themeSelect.replaceChildren(new Option("Tenant default", ""), ...context.themes.map((item) =>
                new Option(`${item.name} (${item.isCustom ? "tenant theme" : "built-in"})`, `${item.isCustom ? "tenantExisting" : "siteBuiltIn"}|${item.name}`)));
            form.hidden = false;
            status.hidden = true;
            preview();
            renderReviews(context.workspaces);
        } catch (error) {
            status.textContent = error.message;
            status.classList.add("error");
        }
    })();
    templateSelect.addEventListener("change", preview);
    alias.addEventListener("input", preview);
    form.addEventListener("submit", async (event) => {
        event.preventDefault();
        const button = event.submitter;
        button.disabled = true;
        status.hidden = false;
        status.classList.remove("error");
        status.textContent = "Submitting workspace request…";
        const value = (name) => form.elements.namedItem(name).value.trim();
        try {
            const response = await fetch("/api/v1/requests/", {
                method: "POST", credentials: "same-origin",
                headers: { "Content-Type": "application/json", "X-CSRF-TOKEN": token },
                body: JSON.stringify({ tenantId: value("tenantId"), templateId: value("templateId"),
                    title: value("title"), alias: value("alias"), owner: value("owner"),
                    backupOwner: value("backupOwner"), hubSiteId: value("hubSiteId") || null,
                    themeMode: value("theme").split("|", 1)[0] || null,
                    themeName: value("theme") ? value("theme").slice(value("theme").indexOf("|") + 1) : null })
            });
            const result = await response.json();
            if (!response.ok) throw new Error(result.error || result.errors?.join(" ") || "The request could not be submitted.");
            status.textContent = result.status === "pending_approval" ? "Request submitted for operator approval." : "Request approved and queued for reconciliation.";
            const selectedTenantId = value("tenantId");
            form.reset();
            form.elements.namedItem("tenantId").value = selectedTenantId;
            preview();
            const refreshed = await fetch("/api/v1/requests/context", { credentials: "same-origin" });
            if (refreshed.ok) renderReviews((await refreshed.json()).workspaces);
        } catch (error) {
            status.textContent = error.message;
            status.classList.add("error");
        } finally {
            button.disabled = false;
        }
    });

    function renderReviews(workspaces) {
        const list = document.getElementById("request-reviews");
        list.replaceChildren();
        const eligible = workspaces.filter((workspace) => workspace.approvalStatus === "approved"
            && workspace.lifecycleState !== "archived");
        if (!eligible.length) {
            const empty = document.createElement("p");
            empty.textContent = "No approved workspaces need owner review.";
            list.append(empty);
            return;
        }
        for (const workspace of eligible) {
            const row = document.createElement("div");
            row.className = "actions";
            const details = document.createElement("span");
            details.textContent = `${workspace.resourceAlias} · ${workspace.attestationStatus.replaceAll("_", " ")} · Review due ${workspace.reviewDueAt ? new Date(workspace.reviewDueAt).toLocaleDateString() : "not set"}`;
            const button = document.createElement("button");
            button.type = "button";
            button.textContent = "Attest and renew";
            button.disabled = !workspace.reviewDueAt;
            button.addEventListener("click", async () => {
                button.disabled = true;
                try {
                    const response = await fetch(`/api/v1/manifests/${workspace.id}/attest`, {
                        method: "POST", credentials: "same-origin",
                        headers: { "X-CSRF-TOKEN": token }
                    });
                    const result = await response.json();
                    if (!response.ok) throw new Error(result.error || "Attestation failed.");
                    status.classList.remove("error");
                    status.hidden = false;
                    status.textContent = `Attestation accepted. New review date: ${new Date(result.reviewDueAt).toLocaleDateString()}.`;
                    const refreshed = await fetch("/api/v1/requests/context", { credentials: "same-origin" });
                    if (refreshed.ok) renderReviews((await refreshed.json()).workspaces);
                } catch (error) {
                    status.classList.add("error");
                    status.hidden = false;
                    status.textContent = error.message;
                    button.disabled = false;
                }
            });
            row.append(details, button);
            list.append(row);
        }
    }
}
