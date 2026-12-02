using System.Text.Json;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.Extensions.Configuration;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Domain;

namespace M365Orchestrator.Infrastructure;

public static class RuntimeSettings
{
    public static async Task RestoreAsync(OrchestratorDb db, IDataProtectionProvider protection,
        IConfiguration configuration, CancellationToken ct)
    {
        var settings = await db.SystemSettings.AsNoTracking().ToDictionaryAsync(s => s.Key, ct);
        SetString(settings, configuration, "entra_client_id", "Entra:ClientId");
        SetString(settings, configuration, "entra_home_tenant_id", "OperatorAuth:HomeTenantId");
        SetString(settings, configuration, "entra_public_origin", "Entra:PublicOrigin");
        foreach (var (key, configurationKey) in RuntimeKeys)
            if (settings.TryGetValue(key, out var row))
                SetValue(configuration, configurationKey, row.ValueJson);
        var protector = protection.CreateProtector("M365Orchestrator.EntraCertificatePassword.v1");
        foreach (var slot in new[] { "primary", "secondary" })
        {
            if (settings.TryGetValue($"entra_certificate_password_{slot}", out var row)
                && JsonSerializer.Deserialize<string>(row.ValueJson) is { Length: > 0 } encrypted)
                configuration[$"Entra:{slot}Password"] = protector.Unprotect(encrypted);
        }
        var runtimeProtector = protection.CreateProtector("M365Orchestrator.RuntimeSetting.v1");
        foreach (var (key, configurationKey) in SecretRuntimeKeys)
            if (settings.TryGetValue(key, out var row)
                && JsonSerializer.Deserialize<string>(row.ValueJson) is { Length: > 0 } encrypted)
                configuration[configurationKey] = runtimeProtector.Unprotect(encrypted);
    }

    public static readonly IReadOnlyDictionary<string, string> RuntimeKeys = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["approver_webhook_url"] = "Notifications:ApproverWebhookUrl",
        ["allowed_webhook_urls"] = "Notifications:AllowedWebhookUrls",
        ["smtp_host"] = "Notifications:SmtpHost",
        ["smtp_port"] = "Notifications:SmtpPort",
        ["smtp_username"] = "Notifications:SmtpUsername",
        ["smtp_from_address"] = "Notifications:FromAddress",
        ["allowed_email_recipients"] = "Notifications:AllowedEmailRecipients",
        ["smtp_enable_ssl"] = "Notifications:EnableSsl",
        ["allowed_graph_scopes"] = "Packages:AllowedGraphScopes",
        ["scheduler_auto_remediate"] = "Scheduler:AutoRemediate",
        ["demo_mode"] = "DEMO_MODE",
        ["demo_workspace_limit"] = "DEMO_TENANT_WORKSPACE_LIMIT",
        ["demo_hourly_job_limit"] = "DEMO_HOURLY_JOB_LIMIT",
        ["demo_ttl_hours"] = "DEMO_TTL_HOURS"
    };

    public static readonly IReadOnlyDictionary<string, string> SecretRuntimeKeys = new Dictionary<string, string>(StringComparer.Ordinal)
    {
        ["smtp_password"] = "Notifications:SmtpPassword"
    };

    public static async Task SaveRuntimeAsync(OrchestratorDb db, IConfiguration configuration,
        IDataProtectionProvider protection, string key, JsonElement value, string? actor, CancellationToken ct)
    {
        if (!RuntimeKeys.TryGetValue(key, out var configKey) && !SecretRuntimeKeys.TryGetValue(key, out configKey!))
            throw new ArgumentException("Unsupported runtime setting.");
        if (SecretRuntimeKeys.ContainsKey(key))
        {
            if (value.ValueKind is not (JsonValueKind.String or JsonValueKind.Null))
                throw new ArgumentException("Secret settings must be strings.");
            var plain = value.ValueKind == JsonValueKind.Null ? "" : value.GetString() ?? "";
            var encrypted = protection.CreateProtector("M365Orchestrator.RuntimeSetting.v1").Protect(plain);
            await PutAsync(db, key, encrypted, true, actor, ct);
            configuration[configKey] = plain;
            return;
        }

        var json = value.GetRawText();
        await PutJsonAsync(db, key, json, actor, ct);
        SetValue(configuration, configKey, json);
    }

    public static async Task<JsonElement?> GetRuntimeValueAsync(OrchestratorDb db, string key,
        IDataProtectionProvider protection, CancellationToken ct)
    {
        var setting = await db.SystemSettings.AsNoTracking().SingleOrDefaultAsync(s => s.Key == key, ct);
        if (setting is null) return null;
        var json = setting.ValueJson;
        if (setting.IsSecret)
        {
            if (JsonSerializer.Deserialize<string>(json) is not { Length: > 0 } encrypted) return null;
            json = JsonSerializer.Serialize(protection.CreateProtector("M365Orchestrator.RuntimeSetting.v1").Unprotect(encrypted));
        }
        using var document = JsonDocument.Parse(json);
        return document.RootElement.Clone();
    }

    private static void SetValue(IConfiguration configuration, string key, string json)
    {
        using var document = JsonDocument.Parse(json);
        if (document.RootElement.ValueKind == JsonValueKind.Array)
        {
            for (var index = 0; index < 100; index++)
                configuration[$"{key}:{index}"] = null;
            configuration[key] = null;
            var itemIndex = 0;
            foreach (var item in document.RootElement.EnumerateArray())
                configuration[$"{key}:{itemIndex++}"] = item.ValueKind == JsonValueKind.String ? item.GetString() : item.GetRawText();
        }
        else
            configuration[key] = document.RootElement.ValueKind == JsonValueKind.String
                ? document.RootElement.GetString() : document.RootElement.GetRawText();
    }

    public static async Task PutAsync(OrchestratorDb db, string key, string value, bool isSecret,
        string? actor, CancellationToken ct)
    {
        var setting = await db.SystemSettings.SingleOrDefaultAsync(s => s.Key == key, ct);
        if (setting is null)
        {
            db.SystemSettings.Add(new SystemSetting
            {
                Key = key, ValueJson = JsonSerializer.Serialize(value), IsSecret = isSecret,
                UpdatedBy = actor, UpdatedAt = DateTimeOffset.UtcNow
            });
        }
        else
        {
            setting.ValueJson = JsonSerializer.Serialize(value);
            setting.IsSecret = isSecret;
            setting.UpdatedBy = actor;
            setting.UpdatedAt = DateTimeOffset.UtcNow;
        }
    }

    private static async Task PutJsonAsync(OrchestratorDb db, string key, string json, string? actor, CancellationToken ct)
    {
        var setting = await db.SystemSettings.SingleOrDefaultAsync(s => s.Key == key, ct);
        if (setting is null)
            db.SystemSettings.Add(new SystemSetting { Key = key, ValueJson = json, UpdatedBy = actor, UpdatedAt = DateTimeOffset.UtcNow });
        else
        {
            setting.ValueJson = json;
            setting.IsSecret = false;
            setting.UpdatedBy = actor;
            setting.UpdatedAt = DateTimeOffset.UtcNow;
        }
    }

    public static async Task<bool> GetBooleanAsync(OrchestratorDb db, string key, CancellationToken ct)
    {
        var value = await db.SystemSettings.AsNoTracking().Where(s => s.Key == key)
            .Select(s => s.ValueJson).SingleOrDefaultAsync(ct);
        return value is "true" or "\"true\"";
    }

    private static void SetString(Dictionary<string, SystemSetting> settings, IConfiguration configuration,
        string key, string configurationKey)
    {
        if (settings.TryGetValue(key, out var row)
            && JsonSerializer.Deserialize<string>(row.ValueJson) is { Length: > 0 } value)
            configuration[configurationKey] = value;
    }
}
