using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Design;

namespace M365Orchestrator.Infrastructure;

public sealed class DesignTimeDb : IDesignTimeDbContextFactory<OrchestratorDb>
{
    public OrchestratorDb CreateDbContext(string[] args) => new(new DbContextOptionsBuilder<OrchestratorDb>()
        .UseNpgsql(Environment.GetEnvironmentVariable("ConnectionStrings__Postgres") ?? "Host=localhost;Database=m365").Options);
}
