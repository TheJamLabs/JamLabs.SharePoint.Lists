using System.Net;
using System.Text;
using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Attributes;
using JamLabs.SharePoint.Lists.Coordination;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Metadata;
using JamLabs.SharePoint.Lists.Migrations;
using JamLabs.SharePoint.Lists.Monitoring;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Permissions;
using JamLabs.SharePoint.Lists.Provisioning;
using JamLabs.SharePoint.Lists.Recommendations;
using JamLabs.SharePoint.Lists.Repositories;
using JamLabs.SharePoint.Lists.Status;
using JamLabs.SharePoint.Lists.Sync;
using JamLabs.SharePoint.Lists.Validation;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class MigrationPlanResolverTests
{
    [Fact]
    public void MigrationPlanResolver_resolves_deterministic_chain()
    {
        var registry = new InMemoryMigrationPlanRegistry();
        registry.Register(new MigrationPlanDefinition(
            "RiskRegister",
            "RiskRecord",
            "v1",
            "v2",
            new[] { new SchemaMigrationStep("s1", 1, "step-1", false, ct => Task.CompletedTask) }));
        registry.Register(new MigrationPlanDefinition(
            "RiskRegister",
            "RiskRecord",
            "v2",
            "v3",
            new[] { new SchemaMigrationStep("s2", 1, "step-2", false, ct => Task.CompletedTask) }));
        var resolver = new MigrationPlanResolver(registry);

        var plan = resolver.Resolve("RiskRegister", "RiskRecord", "v1", "v3");

        Assert.Equal(new[] { "v1", "v2", "v3" }, plan.VersionPath);
        Assert.Equal(2, plan.Steps.Count);
        Assert.Equal("v1->v2:s1", plan.Steps[0].StepId);
        Assert.Equal("v2->v3:s2", plan.Steps[1].StepId);
    }

    [Fact]
    public void MigrationPlanResolver_guards_against_loops_without_target_path()
    {
        var registry = new InMemoryMigrationPlanRegistry();
        registry.Register(new MigrationPlanDefinition(
            "RiskRegister",
            "RiskRecord",
            "v1",
            "v2",
            new[] { new SchemaMigrationStep("s1", 1, "step-1", false, ct => Task.CompletedTask) }));
        registry.Register(new MigrationPlanDefinition(
            "RiskRegister",
            "RiskRecord",
            "v2",
            "v1",
            new[] { new SchemaMigrationStep("s2", 1, "step-2", false, ct => Task.CompletedTask) }));
        var resolver = new MigrationPlanResolver(registry);

        var exception = Assert.Throws<InvalidOperationException>(
            () => resolver.Resolve("RiskRegister", "RiskRecord", "v1", "v3"));

        Assert.Contains("No migration path", exception.Message, StringComparison.OrdinalIgnoreCase);
    }
}
