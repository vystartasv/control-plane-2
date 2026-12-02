const panel = document.querySelector("[data-baselines]");

if (panel) {
    const form = panel.querySelector("[data-baseline-form]");
    const targets = panel.querySelector("[data-baseline-targets]");
    const templateSelect = form.elements.namedItem("templateId");
    const previewButton = form.querySelector("[data-baseline-preview]");
    const prepareButton = form.querySelector("[data-baseline-prepare]");
    const results = panel.querySelector("[data-baseline-results]");
    const status = panel.querySelector("[data-baseline-status]");
    const error = panel.querySelector("[data-baseline-error]");
    let tenants = [];
    let session;
    let requestToken;
    let templates = [];
    let lastPreview;
    let lastPayload;

    const node = (tag, text, className) => {
        const item = document.createElement(tag);
        if (text != null) item.textContent = text;
        if (className) item.className = className;
        return item;
    };

    async function get(path) {
        const response = await fetch(path, { headers: { Accept: "application/json" } });
        const body = await response.json();
        if (!response.ok) throw new Error(body.error || `Request failed (${response.status}).`);
        return body;
    }

    async function post(path, payload) {
        const response = await fetch(path, {
            method: "POST",
            headers: { "Content-Type": "application/json", "X-CSRF-TOKEN": requestToken, Accept: "application/json" },
            body: JSON.stringify(payload)
        });
        const body = await response.json();
        if (!response.ok) throw new Error(body.error || `Request failed (${response.status}).`);
        return body;
    }

    function report(message, isError = false) {
        error.hidden = !isError || !message;
        status.hidden = isError || !message;
        (isError ? error : status).textContent = message || "";
    }

    function clearPreview() {
        lastPreview = null;
        lastPayload = null;
        prepareButton.hidden = true;
        prepareButton.disabled = true;
        results.replaceChildren();
    }

    function selectedRows() {
        return [...targets.querySelectorAll("[data-baseline-target]")].filter((row) => row.querySelector("[type=checkbox]").checked);
    }

    function makePayload(rows = selectedRows()) {
        return {
            templateId: templateSelect.value,
            tenants: rows.map((row) => ({
                tenantId: row.dataset.tenantId,
                title: row.querySelector('[name="title"]').value.trim(),
                alias: row.querySelector('[name="alias"]').value.trim(),
                owner: row.querySelector('[name="owner"]').value.trim(),
                backupOwner: row.querySelector('[name="backupOwner"]').value.trim()
            }))
        };
    }

    function capability(tenant) {
        return session?.isOperator === true || tenant?.canOperate === true;
    }

    function renderTargets() {
        if (!tenants.length) {
            targets.replaceChildren(node("p", "No tenants are assigned to this account.", "empty"));
            return;
        }
        targets.replaceChildren(...tenants.map((tenant) => {
            const row = node("fieldset", null, "baseline-target");
            row.dataset.baselineTarget = "true";
            row.dataset.tenantId = tenant.id;
            const legend = node("legend");
            const checkboxLabel = node("label", null, "checkbox");
            const checkbox = node("input");
            checkbox.type = "checkbox";
            checkbox.setAttribute("aria-label", `Select ${tenant.tenantName || tenant.defaultDomain} for this baseline`);
            checkboxLabel.append(checkbox, node("span", tenant.tenantName || tenant.defaultDomain || tenant.id));
            legend.append(checkboxLabel);
            if (tenant.consentStatus !== "active") legend.append(node("span", ` · ${tenant.consentStatus.replaceAll("_", " ")}`));
            const fields = node("div", null, "fields");
            for (const [name, labelText, type, maxLength] of [
                ["title", "Workspace title", "text", 255],
                ["alias", "Workspace alias", "text", 120],
                ["owner", "Primary owner email", "email", 254],
                ["backupOwner", "Backup owner email", "email", 254]
            ]) {
                const label = node("label", labelText);
                const input = node("input");
                input.name = name;
                input.type = type;
                input.maxLength = maxLength;
                input.required = true;
                input.disabled = true;
                label.append(input);
                fields.append(label);
            }
            checkbox.addEventListener("change", () => {
                fields.querySelectorAll("input").forEach((input) => {
                    input.disabled = !checkbox.checked;
                    input.required = checkbox.checked;
                });
                clearPreview();
                updateTemplates().catch((cause) => report(cause.message, true));
                previewButton.disabled = selectedRows().length === 0;
            });
            row.append(legend, fields);
            return row;
        }));
    }

    async function updateTemplates() {
        const row = selectedRows()[0];
        templateSelect.disabled = !row;
        if (!row) {
            templates = [];
            templateSelect.replaceChildren(new Option("Select a tenant first", ""));
            previewButton.disabled = true;
            return;
        }
        const old = templateSelect.value;
        templates = await get(`/api/v1/templates?tenantId=${encodeURIComponent(row.dataset.tenantId)}`);
        templateSelect.replaceChildren(new Option("Select a template", ""), ...templates.map((template) => {
            const option = new Option(template.name, template.id);
            option.dataset.prefix = template.prefix;
            option.title = template.summary || template.name;
            return option;
        }));
        if (templates.some((template) => template.id === old)) templateSelect.value = old;
        previewButton.disabled = !templateSelect.value || selectedRows().length === 0;
        const prefix = templates.find((template) => template.id === templateSelect.value)?.prefix;
        for (const alias of targets.querySelectorAll('[name="alias"]'))
            alias.placeholder = prefix || "Select a workspace template";
    }

    function showPreview(data) {
        results.replaceChildren(...data.tenants.map((result) => {
            const article = node("article", null, "record baseline-result");
            article.append(node("h3", result.tenantName || result.tenantId));
            article.append(node("p", result.isValid ? "Ready for review" : (result.errors || []).join(" "), result.isValid ? "quiet" : "inline-error"));
            if (result.plan) {
                article.append(node("p", `Target: ${result.plan.targetResourceUri}`));
                article.append(node("p", `Existing workspace records: ${result.plan.existingWorkspaces.length}`));
            }
            if (result.requiredPermissions?.length) {
                const details = node("details", null, "record");
                details.append(node("summary", "Required permissions"));
                const list = node("ul");
                result.requiredPermissions.forEach((permission) => list.append(node("li", permission)));
                details.append(list);
                article.append(details);
            }
            return article;
        }));
    }

    form.addEventListener("input", () => {
        clearPreview();
        report("Changes made. Preview the selected tenants again before preparing manifests.");
    });
    form.addEventListener("change", (event) => {
        if (event.target === templateSelect) {
            clearPreview();
            updateTemplates().catch((cause) => report(cause.message, true));
        }
    });

    form.addEventListener("submit", async (event) => {
        event.preventDefault();
        clearPreview();
        report("");
        const rows = selectedRows();
        if (!rows.length || !templateSelect.value) {
            report("Select a template and at least one tenant.", true);
            return;
        }
        if (!form.reportValidity()) return;
        previewButton.disabled = true;
        try {
            const payload = makePayload(rows);
            lastPreview = await post("/api/v1/baselines/preview", payload);
            lastPayload = JSON.stringify(payload);
            showPreview(lastPreview);
            const mayPrepare = lastPreview.tenants.some((result) => {
                const tenant = tenants.find((item) => item.id === result.tenantId);
                return result.isValid && capability(tenant);
            });
            prepareButton.hidden = !mayPrepare;
            prepareButton.disabled = !mayPrepare;
            report(mayPrepare
                ? "Preview complete. Preparing creates pending manifests only; each tenant must approve before reconciliation."
                : "Preview complete. None of the valid selected tenants has operator access, so these results are read-only.");
        } catch (cause) {
            report(cause.message || "The preview could not be completed.", true);
        } finally {
            previewButton.disabled = !templateSelect.value || selectedRows().length === 0;
        }
    });

    prepareButton.addEventListener("click", async () => {
        if (!lastPreview || JSON.stringify(makePayload()) !== lastPayload) {
            clearPreview();
            report("The inputs changed after preview. Preview them again before preparing.", true);
            return;
        }
        const approvedRows = selectedRows().filter((row) => {
            const tenant = tenants.find((item) => item.id === row.dataset.tenantId);
            const preview = lastPreview.tenants.find((item) => item.tenantId === row.dataset.tenantId);
            return preview?.isValid && capability(tenant);
        });
        if (!approvedRows.length) return;
        prepareButton.disabled = true;
        try {
            const response = await post("/api/v1/baselines/prepare", makePayload(approvedRows));
            results.append(node("h3", "Preparation results"));
            for (const result of response.tenants) {
                const item = node("p", result.prepared
                    ? `${result.tenantName}: pending approval (${result.prepared.manifestId}). Approve, then reconcile it in Workspaces.`
                    : `${result.tenantName || result.tenantId}: ${result.error || "Not prepared."}`,
                result.prepared ? "quiet" : "inline-error");
                results.append(item);
            }
            report("Preparation finished. No M365 changes were queued.");
            prepareButton.hidden = true;
        } catch (cause) {
            report(cause.message || "The baseline could not be prepared.", true);
            prepareButton.disabled = false;
        }
    });

    async function init() {
        try {
            session = await get("/api/v1/session");
            requestToken = session.requestToken;
            tenants = await get("/api/v1/tenants");
            renderTargets();
            await updateTemplates();
            if (!session.isOperator && !session.canOperateTenants)
                report("You can preview baselines. An operator with tenant assignment can prepare them.");
        } catch (cause) {
            targets.replaceChildren(node("p", cause.message || "Tenant data could not be loaded.", "inline-error"));
            report("Baseline operations are unavailable.", true);
        }
    }

    init();
}
