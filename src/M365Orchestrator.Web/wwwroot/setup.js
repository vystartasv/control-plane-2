if (document.querySelector("#setup-error")) {
const errorBox = document.querySelector("#setup-error");
const statusBox = document.querySelector("#setup-status");
const loginForm = document.querySelector("#bootstrap-login-form");
const credentialsForm = document.querySelector("#credentials-form");
const uploadCertificateForm = document.querySelector("#upload-certificate-form");
const mfaSection = document.querySelector("#setup-mfa");
const mfaEnrollment = document.querySelector("#mfa-enrollment");
let enrollmentLoaded = false;
let mfaQrObjectUrl;
let setupStatus;
let requestToken;

function showError(message) {
    errorBox.textContent = message;
    errorBox.hidden = false;
}

function showStatus(message) {
    statusBox.textContent = message;
    statusBox.hidden = false;
}

function clearEnrollmentMaterial() {
    if (mfaQrObjectUrl) URL.revokeObjectURL(mfaQrObjectUrl);
    mfaQrObjectUrl = undefined;
    document.querySelector("#mfa-qr").removeAttribute("src");
    document.querySelector("#mfa-key").value = "";
    document.querySelector("#mfa-account").textContent = "";
    enrollmentLoaded = false;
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

async function refreshRequestToken() {
    const token = await api("/api/v1/setup/token");
    requestToken = token.requestToken;
    document.querySelector("#link-entra-form").elements.__RequestVerificationToken.value = requestToken;
}

async function refresh() {
    const status = await api("/api/v1/setup/status");
    setupStatus = status;
    if (!status.mfaEnrollmentRequired) clearEnrollmentMaterial();
    const mfaSessionReset = status.isAuthenticated && !status.twoFactorEnabled;
    loginForm.hidden = status.isAuthenticated || status.mfaPending || status.setupCompleted && !status.localPasswordEnabled;
    document.querySelector("#bootstrap-login-help").hidden = status.isAuthenticated || status.mfaPending;
    document.querySelector("#mfa-session-reset").hidden = !mfaSessionReset;
    mfaSection.hidden = !status.mfaPending || status.mustChangePassword;
    mfaEnrollment.hidden = !status.mfaEnrollmentRequired;
    document.querySelector("#mfa-title").textContent = status.mfaEnrollmentRequired
        ? "Step 3 · Enroll your authenticator" : "Verify your authenticator";
    if (status.mfaPending && status.mfaEnrollmentRequired && !status.mustChangePassword && !enrollmentLoaded) {
        const enrollment = await api("/api/v1/setup/mfa/enrollment");
        document.querySelector("#mfa-key").value = enrollment.sharedKey;
        document.querySelector("#mfa-account").textContent = enrollment.account;
        if (mfaQrObjectUrl) URL.revokeObjectURL(mfaQrObjectUrl);
        mfaQrObjectUrl = URL.createObjectURL(new Blob([enrollment.qrCodeSvg], { type: "image/svg+xml" }));
        document.querySelector("#mfa-qr").src = mfaQrObjectUrl;
        enrollmentLoaded = true;
    }
    credentialsForm.hidden = !status.mustChangePassword || !(status.isAuthenticated || status.mfaPending);
    document.querySelector("#current-password-field").hidden = status.mustChangePassword;
    document.querySelector("#owner-ready").hidden = !status.isAuthenticated || status.mustChangePassword || mfaSessionReset;
    document.querySelector("#open-admin-workspace").hidden = !status.isAuthenticated || status.mustChangePassword || mfaSessionReset;
    document.querySelector("#link-entra-form").hidden = !status.isAuthenticated || status.mustChangePassword || mfaSessionReset || status.isEntraLinked;
    document.querySelector("#disable-password-form").hidden = !status.isAuthenticated || !status.isEntraSession || !status.localPasswordEnabled;
    document.querySelector("#entra-signin").hidden = !status.setupCompleted;
    document.querySelector("#setup-certificate").hidden = !status.isAuthenticated || status.mustChangePassword || mfaSessionReset || status.setupCompleted;
    document.querySelector("#generate-certificate").hidden = status.hasCertificate;
    document.querySelector("#setup-connect").hidden = !status.isAuthenticated || status.mustChangePassword || mfaSessionReset || status.setupCompleted || !status.hasCertificate;
    uploadCertificateForm.hidden = !status.isAuthenticated || status.mustChangePassword || mfaSessionReset || status.setupCompleted || status.hasCertificate;
    document.querySelector("#download-certificate").hidden = !status.hasCertificate;
    if (status.setupCompleted && status.isAuthenticated && !status.mustChangePassword &&
        document.querySelector("#recovery-codes").hidden) {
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
        await refreshRequestToken();
        enrollmentLoaded = false;
        showStatus(result.mustChangePassword
            ? "Sign-in complete. Enter your real work email and create your Owner password first."
            : result.mfaEnrollmentRequired
                ? "Sign-in complete. Set up an authenticator app to continue."
            : "Enter the code from your authenticator app to continue.");
    });
});

document.querySelector("#mfa-code-form").addEventListener("submit", event => {
    event.preventDefault();
    submit(event.currentTarget, async data => {
        const result = await api("/api/v1/setup/mfa/verify", { code: data.get("code") });
        if (result.recoveryCodes?.length) {
            document.querySelector("#recovery-code-list").textContent = result.recoveryCodes.join("\n");
            document.querySelector("#recovery-codes").hidden = false;
        }
        showStatus("Authenticator verified. Save your recovery codes, then continue to the admin workspace.");
        await refresh();
    });
});

document.querySelector("#show-recovery-form").addEventListener("click", () => {
    document.querySelector("#mfa-recovery-form").hidden = false;
});

document.querySelector("#mfa-recovery-form").addEventListener("submit", event => {
    event.preventDefault();
    submit(event.currentTarget, async data => {
        await api("/api/v1/setup/mfa/recovery", { code: data.get("code") });
        await refresh();
    });
});

document.querySelector("#recovery-codes-saved").addEventListener("click", () => {
    document.querySelector("#recovery-codes").hidden = true;
    refresh().catch(error => showError(error.message));
});

document.querySelector("#mfa-sign-out").addEventListener("click", async () => {
    errorBox.hidden = true;
    try {
        await api("/api/v1/setup/mfa/sign-out", {});
        await refresh();
    } catch (error) {
        showError(error.message);
    }
});

credentialsForm.addEventListener("submit", event => {
    event.preventDefault();
    submit(credentialsForm, async data => {
        if (data.get("password") !== data.get("confirmPassword"))
            throw new Error("The new passwords do not match.");
        const path = setupStatus?.mfaPending
            ? "/api/v1/setup/bootstrap-credentials"
            : "/api/v1/setup/credentials";
        const result = await api(path, {
            email: data.get("email"), currentPassword: data.get("currentPassword") || null,
            password: data.get("password"), confirmPassword: data.get("confirmPassword")
        });
        await refreshRequestToken();
        if (setupStatus?.mfaPending)
            showStatus("Owner account saved. Next, scan the authenticator QR code and enter its six-digit code.");
        return result;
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
    await refreshRequestToken();
    await refresh();
} catch (error) {
    showError(error.message);
}

window.addEventListener("pagehide", clearEnrollmentMaterial);

document.querySelector("#disable-password-form").addEventListener("submit", event => {
    event.preventDefault();
    submit(event.currentTarget, () => api("/api/v1/setup/disable-local-password", {}));
});
}
