if (document.querySelector("#settings-error")) {
    const errorBox = document.querySelector("#settings-error");
    const statusBox = document.querySelector("#settings-status");
    let requestToken;

    function message(target, value) {
        target.textContent = value;
        target.hidden = !value;
    }

    async function api(path, method = "GET", body) {
        const response = await fetch(path, {
            method,
            headers: body === undefined ? {} : { "Content-Type": "application/json", "X-CSRF-TOKEN": requestToken },
            body: body === undefined ? undefined : JSON.stringify(body),
            credentials: "same-origin",
            cache: "no-store"
        });
        const data = response.headers.get("content-type")?.includes("application/json") ? await response.json() : null;
        if (!response.ok) throw new Error(data?.error ?? "The request could not be completed.");
        return data;
    }

    async function refreshCertificates() {
        const result = await api("/api/v1/setup/certificate-status");
        document.querySelector("#active-certificate").textContent = `Active certificate slot: ${result.activeSlot}. Primary: ${result.hasPrimary ? "available" : "not present"}. Secondary: ${result.hasSecondary ? "available" : "not present"}.`;
        document.querySelector("#download-secondary").hidden = !result.hasSecondary;
        document.querySelector("#generate-secondary").disabled = result.hasSecondary;
        document.querySelector("#activate-secondary").disabled = !result.hasSecondary || result.activeSlot === "Secondary";
        document.querySelector("#activate-primary").disabled = !result.hasPrimary || result.activeSlot === "Primary";
        document.querySelector("#retire-primary").disabled = !result.hasPrimary || result.activeSlot !== "Secondary";
    }

    async function run(button, messageText, action) {
        errorBox.hidden = true;
        button.disabled = true;
        try {
            const result = await action();
            if (result?.thumbprint)
                document.querySelector("#secondary-details").textContent = `Thumbprint: ${result.thumbprint} · Expires: ${new Date(result.expiresAt).toLocaleDateString()}`;
            message(statusBox, messageText);
            await refreshCertificates();
        } catch (error) {
            message(errorBox, error.message);
        } finally {
            button.disabled = false;
        }
    }

    document.querySelector("#generate-secondary").addEventListener("click", event =>
        run(event.currentTarget, "Secondary certificate generated. Download its public certificate and upload it to Entra before activation.",
            () => api("/api/v1/setup/generate-secondary-cert", "POST", {})));
    document.querySelector("#activate-secondary").addEventListener("click", event =>
        run(event.currentTarget, "Secondary certificate activated and verified.",
            () => api("/api/v1/setup/activate-secondary-cert", "POST", {})));
    document.querySelector("#activate-primary").addEventListener("click", event =>
        run(event.currentTarget, "Primary certificate reactivated.",
            () => api("/api/v1/setup/activate-primary-cert", "POST", {})));
    document.querySelector("#retire-primary").addEventListener("click", event => {
        if (window.confirm("Permanently delete the primary certificate files and encrypted passphrase?"))
            run(event.currentTarget, "Primary certificate retired.",
                () => api("/api/v1/setup/retire-primary-cert", "POST", {}));
    });

    const settingsForm = document.querySelector("#settings-form");
    const demoForm = document.querySelector("#demo-settings-form");
    const lines = value => Array.isArray(value) ? value.join("\n") : "";
    async function loadSettings() {
        const values = await api("/api/v1/settings");
        settingsForm.elements.namedItem("allowed_webhook_urls").value = lines(values.allowed_webhook_urls);
        settingsForm.elements.namedItem("approver_webhook_url").value = values.approver_webhook_url ?? "";
        settingsForm.elements.namedItem("allowed_graph_scopes").value = lines(values.allowed_graph_scopes);
        settingsForm.elements.namedItem("smtp_host").value = values.smtp_host ?? "";
        settingsForm.elements.namedItem("smtp_port").value = values.smtp_port ?? 587;
        settingsForm.elements.namedItem("smtp_username").value = values.smtp_username ?? "";
        settingsForm.elements.namedItem("smtp_from_address").value = values.smtp_from_address ?? "";
        settingsForm.elements.namedItem("allowed_email_recipients").value = lines(values.allowed_email_recipients);
        settingsForm.elements.namedItem("smtp_password").placeholder = values.smtp_password?.configured
            ? "Saved password is set; leave blank to keep it" : "SMTP password";
        settingsForm.elements.namedItem("smtp_enable_ssl").checked = values.smtp_enable_ssl === true;
        demoForm.elements.namedItem("demo_mode").checked = values.demo_mode === true;
        demoForm.elements.namedItem("scheduler_auto_remediate").checked = values.scheduler_auto_remediate === true;
        demoForm.elements.namedItem("demo_workspace_limit").value = values.demo_workspace_limit ?? 10;
        demoForm.elements.namedItem("demo_hourly_job_limit").value = values.demo_hourly_job_limit ?? 60;
        demoForm.elements.namedItem("demo_ttl_hours").value = values.demo_ttl_hours ?? 24;
    }

    settingsForm.addEventListener("submit", async event => {
        event.preventDefault();
        const button = event.submitter;
        button.disabled = true;
        try {
            const field = name => settingsForm.elements.namedItem(name).value.trim();
            const save = (key, value) => api(`/api/v1/settings/${key}`, "PUT", { value });
            await save("allowed_webhook_urls", field("allowed_webhook_urls").split(/\r?\n/).map(x => x.trim()).filter(Boolean));
            await save("approver_webhook_url", field("approver_webhook_url"));
            await save("allowed_graph_scopes", field("allowed_graph_scopes").split(/\r?\n/).map(x => x.trim()).filter(Boolean));
            await save("allowed_email_recipients", field("allowed_email_recipients").split(/\r?\n/).map(x => x.trim()).filter(Boolean));
            await save("smtp_host", field("smtp_host"));
            await save("smtp_port", Number(field("smtp_port")));
            await save("smtp_username", field("smtp_username"));
            await save("smtp_from_address", field("smtp_from_address"));
            await save("smtp_enable_ssl", settingsForm.elements.namedItem("smtp_enable_ssl").checked);
            const password = settingsForm.elements.namedItem("smtp_password").value;
            if (password) await save("smtp_password", password);
            settingsForm.elements.namedItem("smtp_password").value = "";
            await loadSettings();
            message(statusBox, "Notification settings saved.");
        } catch (error) { message(errorBox, error.message); }
        finally { button.disabled = false; }
    });

    document.querySelector("#clear-smtp-password").addEventListener("click", async event => {
        if (!window.confirm("Clear the saved SMTP password? Email notifications will stop until a new password is saved.")) return;
        event.currentTarget.disabled = true;
        try {
            await api("/api/v1/settings/smtp_password", "PUT", { value: null });
            await loadSettings();
            message(statusBox, "Saved SMTP password cleared.");
        } catch (error) { message(errorBox, error.message); }
        finally { event.currentTarget.disabled = false; }
    });

    demoForm.addEventListener("submit", async event => {
        event.preventDefault();
        const button = event.submitter;
        button.disabled = true;
        try {
            await api("/api/v1/settings/demo_mode", "PUT", { value: demoForm.elements.namedItem("demo_mode").checked });
            await api("/api/v1/settings/scheduler_auto_remediate", "PUT", { value: demoForm.elements.namedItem("scheduler_auto_remediate").checked });
            await api("/api/v1/settings/demo_workspace_limit", "PUT", { value: Number(demoForm.elements.namedItem("demo_workspace_limit").value) });
            await api("/api/v1/settings/demo_hourly_job_limit", "PUT", { value: Number(demoForm.elements.namedItem("demo_hourly_job_limit").value) });
            await api("/api/v1/settings/demo_ttl_hours", "PUT", { value: Number(demoForm.elements.namedItem("demo_ttl_hours").value) });
            message(statusBox, "Evaluation settings saved.");
        } catch (error) { message(errorBox, error.message); }
        finally { button.disabled = false; }
    });

    (async () => {
        try {
            requestToken = (await api("/api/v1/session")).requestToken;
            await Promise.all([refreshCertificates(), loadSettings()]);
        } catch (error) { message(errorBox, error.message); }
    })();
}
