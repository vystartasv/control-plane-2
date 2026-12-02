using Microsoft.EntityFrameworkCore;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.AspNetCore.DataProtection;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Infrastructure.Entra;
using M365Orchestrator.Workloads.SharePoint.TenantOperations;
using M365Orchestrator.Worker;

var builder = Host.CreateApplicationBuilder(args.Where(a => a != "--migrate").ToArray());
builder.Services.AddOrchestratorStorage(builder.Configuration);
var keyDirectory = builder.Configuration["DataProtection:KeyDirectory"] ?? "/data/keys";
Directory.CreateDirectory(keyDirectory);
builder.Services.AddDataProtection().SetApplicationName("M365Orchestrator")
    .PersistKeysToFileSystem(new DirectoryInfo(keyDirectory));
if (args.Contains("--migrate"))
{
    using var migrationHost = builder.Build();
    await using var scope = migrationHost.Services.CreateAsyncScope();
    var db = scope.ServiceProvider.GetRequiredService<OrchestratorDb>();
    await db.Database.OpenConnectionAsync();
    var connection = db.Database.GetDbConnection();
    await using (var command = connection.CreateCommand())
    {
        command.CommandText = "SELECT pg_try_advisory_lock(48676081)";
        while (!Equals(await command.ExecuteScalarAsync(), true))
            await Task.Delay(TimeSpan.FromSeconds(2));
    }
    try { await db.Database.MigrateAsync(); }
    finally
    {
        await using var command = connection.CreateCommand();
        command.CommandText = "SELECT pg_advisory_unlock(48676081)";
        await command.ExecuteScalarAsync();
        await db.Database.CloseConnectionAsync();
    }
    return;
}

builder.Services.AddEntraTokens(builder.Configuration);
builder.Services.AddSharePointWorkloads(builder.Configuration);
builder.Services.AddScoped<JobProcessor>();
builder.Services.AddHostedService<JobRunner>();
builder.Services.AddHostedService<WorkspaceScheduler>();
var host = builder.Build();
await using (var scope = host.Services.CreateAsyncScope())
    await RuntimeSettings.RestoreAsync(scope.ServiceProvider.GetRequiredService<OrchestratorDb>(),
        scope.ServiceProvider.GetRequiredService<IDataProtectionProvider>(), builder.Configuration, CancellationToken.None);
await host.RunAsync();
