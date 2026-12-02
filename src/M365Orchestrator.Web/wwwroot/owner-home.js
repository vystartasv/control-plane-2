const home = document.querySelector("[data-owner-home]");

if (home) {
    const content = home.querySelector("[data-owner-home-content]");
    const countFields = [
        ["Workspaces", "workspaceCount", "workspaces"],
        ["Pending approvals", "pendingApprovalCount", "workspaces"],
        ["Drifted workspaces", "driftedCount", "workspaces"],
        ["Overdue attestations", "overdueAttestationCount", "workspaces"],
        ["Reviews due in the next 30 days", "reviewsDueNext30DaysCount", "workspaces"],
        ["Active jobs", "activeJobCount", "jobs"],
        ["Failed jobs in the last 7 days", "failedJobCountLast7Days", "jobs"]
    ];
    const issueFilters = [
        ["Recorded errors", (tenant) => Boolean(tenant.lastError)],
        ["Pending approvals", (tenant) => tenant.pendingApprovalCount > 0],
        ["Drift", (tenant) => tenant.driftedCount > 0],
        ["Overdue attestations", (tenant) => tenant.overdueAttestationCount > 0],
        ["Reviews due in 30 days", (tenant) => tenant.reviewsDueNext30DaysCount > 0],
        ["Failed jobs", (tenant) => tenant.failedJobCountLast7Days > 0]
    ];

    const make = (tag, text, className) => {
        const node = document.createElement(tag);
        if (text != null) node.textContent = text;
        if (className) node.className = className;
        return node;
    };
    const readable = (value) => String(value || "Unknown").replaceAll("_", " ").replace(/^./, (letter) => letter.toUpperCase());
    const displayDate = (value) => value ? new Intl.DateTimeFormat(undefined, { dateStyle: "medium", timeStyle: "short" }).format(new Date(value)) : "Not available";
    const count = (tenant, field) => Number.isInteger(tenant[field]) ? tenant[field] : 0;
    const attention = (tenant) => tenant.consentStatus !== "active" || Boolean(tenant.lastError)
        || ["pendingApprovalCount", "driftedCount", "overdueAttestationCount", "reviewsDueNext30DaysCount", "failedJobCountLast7Days"].some((field) => count(tenant, field) > 0);
    const countLink = (name, value, section) => {
        const item = make("div", null, "owner-home-count");
        const link = make("a", String(value));
        link.href = `#${section}`;
        link.setAttribute("aria-label", `${name}: ${value}; view ${section}`);
        item.append(make("span", name), link);
        return item;
    };

    function makeFilters(tenants) {
        const filters = make("div", null, "owner-home-filters");
        const searchLabel = make("label", "Search tenants", "owner-home-search");
        const search = make("input");
        search.type = "search";
        search.placeholder = "Name, domain, ID, or error";
        search.setAttribute("aria-label", "Search tenant name, domain, ID, or recorded error");
        searchLabel.append(search);
        const statusLabel = make("label", "Consent status");
        const status = make("select");
        status.setAttribute("aria-label", "Filter by consent status");
        status.append(new Option("All statuses", ""));
        [...new Set(tenants.map((tenant) => tenant.consentStatus || "unknown"))].sort().forEach((value) => status.append(new Option(readable(value), value)));
        statusLabel.append(status);
        filters.append(searchLabel, statusLabel);
        for (const [label] of issueFilters) {
            const id = `owner-filter-${label.toLowerCase().replaceAll(/[^a-z0-9]+/g, "-")}`;
            const wrapper = make("label", null, "checkbox owner-home-filter");
            const checkbox = make("input");
            checkbox.type = "checkbox";
            checkbox.id = id;
            wrapper.append(checkbox, make("span", label));
            filters.append(wrapper);
        }
        return { filters, search, status, checks: [...filters.querySelectorAll('input[type="checkbox"]')] };
    }

    function tenantCard(tenant, multiple) {
        const article = make("article", null, "owner-home-tenant");
        const name = tenant.tenantName || tenant.defaultDomain || tenant.tenantId || "Tenant";
        const heading = make("h3");
        const tenantLink = make("a", name);
        tenantLink.href = "#tenants";
        heading.append(tenantLink);
        article.append(heading);
        const identity = make("p", null, "owner-home-identity");
        identity.append(make("strong", multiple ? "Domain: " : "Tenant: "), tenant.defaultDomain || tenant.tenantId || "Unknown");
        article.append(identity);

        const status = make("dl", null, "owner-home-status");
        for (const [label, value] of [
            ["Consent", readable(tenant.consentStatus)],
            ["Last health check", displayDate(tenant.lastHealthCheckAt)],
            ["Latest audit event", displayDate(tenant.latestAuditAt)]
        ]) {
            const pair = make("div");
            pair.append(make("dt", label), make("dd", value));
            status.append(pair);
        }
        article.append(status);
        if (tenant.lastError) article.append(make("p", `Last recorded error: ${tenant.lastError}`, "owner-home-last-error"));

        const counts = make("div", null, "owner-home-counts");
        for (const [label, field, section] of countFields) counts.append(countLink(label, count(tenant, field), section));
        article.append(counts);
        return article;
    }

    function render(tenants, controls, totals, list) {
        const query = controls.search.value.trim().toLowerCase();
        const selectedStatus = controls.status.value;
        const selectedIssues = issueFilters.filter((_, index) => controls.checks[index].checked);
        const visible = tenants.filter((tenant) => {
            const searchable = [tenant.tenantName, tenant.defaultDomain, tenant.tenantId, tenant.lastError].join(" ").toLowerCase();
            return (!query || searchable.includes(query))
                && (!selectedStatus || (tenant.consentStatus || "unknown") === selectedStatus)
                && selectedIssues.every(([, matches]) => matches(tenant));
        });
        list.replaceChildren(...visible.map((tenant) => tenantCard(tenant, tenants.length > 1)));
        const result = home.querySelector("[data-owner-home-results]");
        result.textContent = visible.length ? `Showing ${visible.length} of ${tenants.length} tenants.` : "No tenants match these filters.";
        result.className = visible.length ? "quiet owner-home-results" : "empty owner-home-results";
        for (const [field, node] of totals) node.textContent = String(field === "attention" ? tenants.filter(attention).length : field === "tenants" ? tenants.length : tenants.reduce((sum, tenant) => sum + count(tenant, field), 0));
    }

    async function load() {
        content.setAttribute("role", "status");
        home.setAttribute("aria-busy", "true");
        content.replaceChildren(make("p", "Loading tenant overview…", "empty"));
        try {
            const sessionResponse = await fetch("/api/v1/session", { headers: { Accept: "application/json" } });
            if (!sessionResponse.ok) throw new Error("The owner session could not be checked.");
            const session = await sessionResponse.json();
            if (!session.isOperator) {
                home.hidden = true;
                return;
            }
            const response = await fetch("/api/v1/owner-home", { headers: { Accept: "application/json" } });
            if (!response.ok) throw new Error(response.status === 401 || response.status === 403 ? "You do not have access to the owner overview." : "The tenant overview could not be loaded.");
            const data = await response.json();
            if (!Array.isArray(data.tenants)) throw new Error("The tenant overview response was invalid.");
            if (!data.tenants.length) {
                content.replaceChildren(make("p", "No tenant records are available yet.", "empty"));
            } else {
                const totalsSection = make("div", null, "owner-home-summary");
                totalsSection.append(make("h3", "Portfolio totals"));
                const totals = make("div", null, "owner-home-counts owner-home-totals");
                const totalNodes = [];
                for (const [label, field, section] of [["Tenants", "tenants", "tenants"], ["Needs attention", "attention", "tenants"], ...countFields.map(([label, field, section]) => [label, field, section])]) {
                    const item = make("div", null, "owner-home-count");
                    const link = make("a", "0");
                    link.href = `#${section}`;
                    link.setAttribute("aria-label", `${label} across all tenants; view ${section}`);
                    item.append(make("span", label), link);
                    totals.append(item);
                    totalNodes.push([field, link]);
                }
                totalsSection.append(totals);
                const { filters, search, status, checks } = makeFilters(data.tenants);
                const tenantHeading = make("h3", "Tenants", "owner-home-filter-heading");
                const results = make("p", "", "quiet owner-home-results");
                const list = make("div", null, data.tenants.length === 1 ? "owner-home-single" : "owner-home-list");
                content.replaceChildren(totalsSection, tenantHeading, filters, results, list);
                const controls = { search, status, checks };
                for (const control of [search, status, ...checks]) control.addEventListener("input", () => render(data.tenants, controls, totalNodes, list));
                render(data.tenants, controls, totalNodes, list);
            }
        } catch (error) {
            const message = make("p", error instanceof Error ? error.message : "The tenant overview could not be loaded.", "empty");
            content.setAttribute("role", "alert");
            const retry = make("button", "Try again");
            retry.type = "button";
            retry.addEventListener("click", load);
            content.replaceChildren(message, retry);
        } finally {
            home.setAttribute("aria-busy", "false");
        }
    }

    load();
}
