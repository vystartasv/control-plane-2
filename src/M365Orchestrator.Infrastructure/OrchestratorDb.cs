using System.Text.RegularExpressions;
using Microsoft.AspNetCore.Identity;
using Microsoft.AspNetCore.Identity.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Infrastructure;
using Microsoft.EntityFrameworkCore.Migrations;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using M365Orchestrator.Domain;
using StackExchange.Redis;
using Npgsql;

namespace M365Orchestrator.Infrastructure;

public sealed class OrchestratorDb(DbContextOptions<OrchestratorDb> options)
    : IdentityDbContext<LocalAdmin, IdentityRole<Guid>, Guid>(options)
{
    public DbSet<Tenant> Tenants => Set<Tenant>();
    public DbSet<Package> Packages => Set<Package>();
    public DbSet<TenantPackageDeployment> Deployments => Set<TenantPackageDeployment>();
    public DbSet<WorkspaceManifest> Manifests => Set<WorkspaceManifest>();
    public DbSet<Job> Jobs => Set<Job>();
    public DbSet<AuditLog> AuditLogs => Set<AuditLog>();
    public DbSet<SystemSetting> SystemSettings => Set<SystemSetting>();
    public DbSet<LocalAdmin> LocalAdmins => Set<LocalAdmin>();
    public DbSet<WorkspaceTemplate> WorkspaceTemplates => Set<WorkspaceTemplate>();

    protected override void OnModelCreating(ModelBuilder model)
    {
        base.OnModelCreating(model);
        Configure(model);
    }

    internal static void Configure(ModelBuilder model)
    {
        model.Entity<Tenant>().ToTable("tenants").HasIndex(t => t.EntraTenantId).IsUnique();
        model.Entity<Package>().ToTable("packages").HasIndex(p => new { p.WorkloadType, p.SolutionId, p.Version }).IsUnique();
        model.Entity<TenantPackageDeployment>().ToTable("tenant_package_deployments")
            .HasIndex(d => new { d.TenantId, d.SolutionId }).IsUnique();
        model.Entity<WorkspaceManifest>().ToTable("workspace_manifests")
            .HasIndex(m => new { m.TenantId, m.WorkloadType, m.TargetResourceUri }).IsUnique();
        model.Entity<Job>().ToTable("jobs");
        model.Entity<AuditLog>().ToTable("audit_logs");
        model.Entity<SystemSetting>().ToTable("system_settings").HasKey(s => s.Key);
        model.Entity<SystemSetting>().Property(s => s.Key).HasMaxLength(200);
        model.Entity<LocalAdmin>().ToTable("local_admins");
        model.Entity<LocalAdmin>().HasIndex(a => a.NormalizedEmail).IsUnique()
            .HasDatabaseName("email_index");
        model.Entity<IdentityRole<Guid>>().ToTable("identity_roles");
        model.Entity<IdentityUserClaim<Guid>>().ToTable("identity_user_claims");
        model.Entity<IdentityUserRole<Guid>>().ToTable("identity_user_roles");
        model.Entity<IdentityUserLogin<Guid>>().ToTable("identity_user_logins");
        model.Entity<IdentityRoleClaim<Guid>>().ToTable("identity_role_claims");
        model.Entity<IdentityUserToken<Guid>>().ToTable("identity_user_tokens");
        model.Entity<WorkspaceTemplate>().ToTable("workspace_templates");
        model.Entity<WorkspaceTemplate>().HasIndex(t => t.Slug).IsUnique()
            .HasFilter("tenant_id IS NULL").HasDatabaseName("idx_workspace_templates_global_slug");
        model.Entity<WorkspaceTemplate>().HasIndex(t => new { t.TenantId, t.Slug }).IsUnique()
            .HasFilter("tenant_id IS NOT NULL").HasDatabaseName("idx_workspace_templates_tenant_slug");
        model.Entity<WorkspaceTemplate>().HasOne<Tenant>().WithMany().HasForeignKey(t => t.TenantId)
            .OnDelete(DeleteBehavior.Cascade);

        model.Entity<TenantPackageDeployment>().HasOne<Tenant>().WithMany().HasForeignKey(d => d.TenantId);
        model.Entity<TenantPackageDeployment>().HasOne<Package>().WithMany().HasForeignKey(d => d.PackageId);
        model.Entity<WorkspaceManifest>().HasOne<Tenant>().WithMany().HasForeignKey(m => m.TenantId);
        model.Entity<WorkspaceManifest>().HasOne<WorkspaceTemplate>().WithMany().HasForeignKey(m => m.TemplateId)
            .OnDelete(DeleteBehavior.SetNull);
        model.Entity<Job>().HasOne<Tenant>().WithMany().HasForeignKey(j => j.TenantId);
        model.Entity<Job>().HasOne<WorkspaceManifest>().WithMany().HasForeignKey(j => j.WorkspaceManifestId)
            .OnDelete(DeleteBehavior.SetNull);
        model.Entity<AuditLog>().HasOne<Tenant>().WithMany().HasForeignKey(a => a.TenantId);
        model.Entity<AuditLog>().HasOne<Job>().WithMany().HasForeignKey(a => a.JobId).OnDelete(DeleteBehavior.SetNull);
        model.Entity<AuditLog>().HasOne<WorkspaceManifest>().WithMany().HasForeignKey(a => a.WorkspaceManifestId)
            .OnDelete(DeleteBehavior.SetNull);
        model.Entity<WorkspaceManifest>().Property<uint>("Version").IsRowVersion();
        model.Entity<Tenant>().Property<uint>("Version").IsRowVersion();

        foreach (var entity in model.Model.GetEntityTypes())
        {
            foreach (var property in entity.GetProperties())
            {
                property.SetColumnName(Regex.Replace(property.Name, "(?<!^)[A-Z]", "_$0").ToLowerInvariant());
                if (property.Name == "Version" && property.ClrType == typeof(uint))
                    property.SetColumnName("xmin");
                if (property.Name.EndsWith("Json", StringComparison.Ordinal))
                    property.SetColumnType("jsonb");
            }
        }
    }
}

public static class StorageRegistration
{
    public static IServiceCollection AddOrchestratorStorage(this IServiceCollection services, IConfiguration configuration)
    {
        var postgres = new NpgsqlConnectionStringBuilder(configuration.GetConnectionString("Postgres")
            ?? throw new InvalidOperationException("Postgres connection is required."));
        if (configuration["Database:PasswordFile"] is { Length: > 0 } passwordFile)
            postgres.Password = File.ReadAllText(passwordFile).TrimEnd('\r', '\n');
        services.AddDbContext<OrchestratorDb>(options => options.UseNpgsql(postgres.ConnectionString));
        services.AddScoped<OrchestratorStore>();
        services.AddSingleton<IConnectionMultiplexer>(_ => ConnectionMultiplexer.Connect(
            configuration.GetConnectionString("Redis") ?? "localhost:6379,abortConnect=false"));
        return services;
    }
}
