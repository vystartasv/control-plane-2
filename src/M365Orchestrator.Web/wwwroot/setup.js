if (document.querySelector("#setup-error")) {
const errorBox = document.querySelector("#setup-error");
const statusBox = document.querySelector("#setup-status");
const loginForm = document.querySelector("#bootstrap-login-form");
const credentialsForm = document.querySelector("#credentials-form");
const uploadCertificateForm = document.querySelector("#upload-certificate-form");
let requestToken;

function showError(message) {
    errorBox.textContent = message;
    errorBox.hidden = false;
}

function showStatus(message) {
    statusBox.textContent = message;
    statusBox.hidden = false;
}

async function api(path, body) {
    const response = await fetch(path, {
        method: body === undefined ? "GET" : "POST",
        headers: body === undefined ? {} : { "Content-Type": "application/json", "X-CSRF-TOKEN": requestToken },
        body: body === undefined ? undefined : JSON.stringify(body),
        credentials: "same-origin"
    });
    if (response.redirected) {
        window.location.assign(response.url);
        return null;
    }
    const result = response.headers.get("content-type")?.includes("application/json") ? await response.json() : null;
    if (!response.ok) throw new Error(result?.error ?? "The request could not be completed.");
    return result;
}

async function refresh() {
    const status = await api("/api/v1/setup/status");
    loginForm.hidden = status.isAuthenticated || status.setupCompleted && !status.localPasswordEnabled;
    credentialsForm.hidden = !status.isAuthenticated || !status.mustChangePassword;
    document.querySelector("#current-password-field").hidden = status.mustChangePassword;
    document.querySelector("#owner-ready").hidden = !status.isAuthenticated || status.mustChangePassword;
    document.querySelector("#open-admin-workspace").hidden = !status.isAuthenticated || status.mustChangePassword;
    document.querySelector("#link-entra-form").hidden = !status.isAuthenticated || status.mustChangePassword || status.isEntraLinked;
    document.querySelector("#disable-password-form").hidden = !status.isAuthenticated || !status.isEntraSession || !status.localPasswordEnabled;
    document.querySelector("#entra-signin").hidden = !status.setupCompleted;
    document.querySelector("#setup-certificate").hidden = !status.isAuthenticated || status.mustChangePassword || status.setupCompleted;
    document.querySelector("#generate-certificate").hidden = status.hasCertificate;
    document.querySelector("#setup-connect").hidden = !status.isAuthenticated || status.mustChangePassword || status.setupCompleted || !status.hasCertificate;
    uploadCertificateForm.hidden = !status.isAuthenticated || status.mustChangePassword || status.setupCompleted || status.hasCertificate;
    document.querySelector("#download-certificate").hidden = !status.hasCertificate;
    if (status.setupCompleted && status.isAuthenticated && !status.mustChangePassword) {
        showStatus("Setup is complete. Opening the admin workspace…");
        window.location.assign("/admin");
    }
}

async function submit(form, operation) {
    errorBox.hidden = true;
    try {
        await operation(new FormData(form));
        form.reset();
        await refresh();
    } catch (error) {
        showError(error.message);
    }
}

loginForm.addEventListener("submit", event => {
    event.preventDefault();
    submit(loginForm, async data => {
        const result = await api("/api/v1/setup/bootstrap-login", {
            email: data.get("email"), password: data.get("password")
        });
        showStatus(result.mustChangePassword ? "Sign-in complete. Create the Owner account to continue." : "Owner account ready.");
    });
});

credentialsForm.addEventListener("submit", event => {
    event.preventDefault();
    submit(credentialsForm, data => {
        if (data.get("password") !== data.get("confirmPassword"))
            throw new Error("The new passwords do not match.");
        return api("/api/v1/setup/credentials", {
            email: data.get("email"), currentPassword: data.get("currentPassword") || null,
            password: data.get("password"), confirmPassword: data.get("confirmPassword")
        });
    });
});

document.querySelector("#generate-certificate").addEventListener("click", async event => {
    errorBox.hidden = true;
    event.currentTarget.disabled = true;
    try {
        const result = await api("/api/v1/setup/generate-cert", {});
        document.querySelector("#certificate-details").textContent = `Thumbprint: ${result.thumbprint} · Expires: ${new Date(result.expiresAt).toLocaleDateString()}`;
        showStatus("Certificate created. Download the public certificate and upload it to your Entra app.");
        await refresh();
    } catch (error) {
        showError(error.message);
    } finally {
        event.currentTarget.disabled = false;
    }
});

uploadCertificateForm.addEventListener("submit", async event => {
    event.preventDefault();
    errorBox.hidden = true;
    const button = uploadCertificateForm.querySelector("button[type=submit]");
    button.disabled = true;
    try {
        const response = await fetch("/api/v1/setup/upload-cert", {
            method: "POST", headers: { "X-CSRF-TOKEN": requestToken },
            body: new FormData(uploadCertificateForm), credentials: "same-origin"
        });
        const result = response.headers.get("content-type")?.includes("application/json") ? await response.json() : null;
        if (!response.ok) throw new Error(result?.error ?? "The certificate upload could not be completed.");
        document.querySelector("#certificate-details").textContent = `Thumbprint: ${result.thumbprint} · Expires: ${new Date(result.expiresAt).toLocaleDateString()}`;
        uploadCertificateForm.reset();
        showStatus("Certificate protected and installed. Download the public certificate and upload it to your Entra app.");
        await refresh();
    } catch (error) {
        showError(error.message);
    } finally {
        button.disabled = false;
    }
});

const completeForm = document.querySelector("#complete-setup-form");
completeForm.addEventListener("submit", event => {
    event.preventDefault();
    submit(completeForm, data => api("/api/v1/setup/complete", {
        tenantId: data.get("tenantId"), clientId: data.get("clientId")
    }));
});

try {
    const token = await api("/api/v1/setup/token");
    requestToken = token.requestToken;
    document.querySelector("#link-entra-form").elements.__RequestVerificationToken.value = requestToken;
    await refresh();
} catch (error) {
    showError(error.message);
}

document.querySelector("#disable-password-form").addEventListener("submit", event => {
    event.preventDefault();
    submit(event.currentTarget, () => api("/api/v1/setup/disable-local-password", {}));
});
}
