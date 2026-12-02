using System.Net;
using System.Threading.RateLimiting;
using Microsoft.AspNetCore.HttpOverrides;
using Microsoft.AspNetCore.Identity;
using Microsoft.AspNetCore.DataProtection;
using Microsoft.AspNetCore.RateLimiting;
using Microsoft.EntityFrameworkCore;
using M365Orchestrator.Infrastructure;
using M365Orchestrator.Domain;
using M365Orchestrator.Web;
using M365Orchestrator.Web.Auth;
using M365Orchestrator.Web.Components;
using M365Orchestrator.Workloads.SharePoint.TenantOperations;

var builder = WebApplication.CreateBuilder(args);
builder.Configuration.AddInMemoryCollection();
builder.WebHost.ConfigureKestrel(options => options.Limits.MaxRequestBodySize = 128 * 1024 * 1024);
builder.Services.AddOrchestratorStorage(builder.Configuration);
builder.Services.AddSharePointWorkloads(builder.Configuration);
builder.Services.AddEntraWebAuth(builder.Configuration);
builder.Services.AddRateLimiter(options => options.AddFixedWindowLimiter("setup-login", limiter =>
{
    limiter.PermitLimit = 6;
    limiter.Window = TimeSpan.FromMinutes(15);
    limiter.QueueLimit = 0;
}));
builder.Services.AddHttpContextAccessor();
builder.Services.AddScoped<PortalScope>();
builder.Services.AddAntiforgery(options =>
{
    options.HeaderName = "X-CSRF-TOKEN";
    options.Cookie.SecurePolicy = CookieSecurePolicy.SameAsRequest;
});
builder.Services.AddRazorComponents().AddInteractiveServerComponents();
var protection = builder.Services.AddDataProtection().SetApplicationName("M365Orchestrator");
var keyDirectory = builder.Configuration["DataProtection:KeyDirectory"] ?? "/data/keys";
Directory.CreateDirectory(keyDirectory);
protection.PersistKeysToFileSystem(new DirectoryInfo(keyDirectory));

if (IPAddress.TryParse(builder.Configuration["Proxy:Address"], out var proxy))
{
    builder.Services.Configure<ForwardedHeadersOptions>(options =>
    {
        options.ForwardedHeaders = ForwardedHeaders.XForwardedFor | ForwardedHeaders.XForwardedProto;
        options.KnownProxies.Add(proxy);
        options.ForwardLimit = 1;
    });
}

var app = builder.Build();
await using (var startupScope = app.Services.CreateAsyncScope())
{
    var db = startupScope.ServiceProvider.GetRequiredService<OrchestratorDb>();
    var logger = startupScope.ServiceProvider.GetRequiredService<ILoggerFactory>().CreateLogger("Startup");
    await RuntimeSettings.RestoreAsync(db,
        startupScope.ServiceProvider.GetRequiredService<IDataProtectionProvider>(), app.Configuration, CancellationToken.None);
    await BootstrapAdminInitializer.InitializeAsync(db, app.Configuration,
        startupScope.ServiceProvider.GetRequiredService<UserManager<LocalAdmin>>(),
        startupScope.ServiceProvider.GetRequiredService<RoleManager<IdentityRole<Guid>>>(), logger, CancellationToken.None);
    await WorkspaceTemplates.SeedAsync(db, CancellationToken.None);
}
app.UseForwardedHeaders();
app.UseRateLimiter();
app.Use(async (context, next) =>
{
    if (context.Request.Path.Value is "/" or "/admin" or "/admin/settings" or "/onboarding" or "/request")
    {
        var db = context.RequestServices.GetRequiredService<OrchestratorDb>();
        if (await db.LocalAdmins.AnyAsync(a => a.IsEnabled && a.MustChangePassword, context.RequestAborted))
        {
            context.Response.Redirect("/setup");
            return;
        }
    }
    await next();
});
app.UseStatusCodePages();
app.UseExceptionHandler(handler => handler.Run(context => Results.Problem(
    title: "The request could not be completed.", statusCode: 500).ExecuteAsync(context)));
app.UseStaticFiles();
app.UseAuthentication();
app.UseAuthorization();
app.UseAntiforgery();
app.MapGet("/healthz", async (OrchestratorDb db, CancellationToken ct) =>
    await db.Database.CanConnectAsync(ct) ? Results.Ok(new { status = "ready" }) : Results.StatusCode(503));
app.MapGet("/metrics", async (OrchestratorDb db, CancellationToken ct) =>
{
    var queued = await db.Jobs.CountAsync(j => j.Status == "queued", ct);
    var running = await db.Jobs.CountAsync(j => j.Status == "running", ct);
    var failed = await db.Jobs.CountAsync(j => j.Status == "failed_terminal" || j.Status == "dead_letter", ct);
    return Results.Text($"m365_orchestrator_jobs{{status=\"queued\"}} {queued}\nm365_orchestrator_jobs{{status=\"running\"}} {running}\nm365_orchestrator_jobs{{status=\"failed\"}} {failed}\n",
        "text/plain; version=0.0.4; charset=utf-8");
});
app.MapEntraAuth();
app.MapSetupApi();
app.MapPortalApi();
app.MapOwnerHomeApi();
app.MapBaselineOperationsApi();
app.MapPermissionInventoryApi();
app.MapWorkspaceRequests();
app.MapGet("/onboarding", () => Results.LocalRedirect("/admin"))
    .RequireAuthorization(EntraWebAuth.Owner);
app.MapGet("/request", () => Results.LocalRedirect("/admin#workspaces"))
    .RequireAuthorization(EntraWebAuth.Owner);
app.MapRazorComponents<App>().AddInteractiveServerRenderMode();
await app.RunAsync();

public partial class Program;
