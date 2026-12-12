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

public sealed class SchemaDiffEngineTests
{
    [Fact]
    public void SchemaDiffEngine_builds_machine_readable_reconciliation_plan()
    {
        var engine = new SchemaDiffEngine();
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v2",
            new[]
            {
                new ColumnSchemaDefinition("Title", SharePointColumnType.Text),
                new ColumnSchemaDefinition("Category", SharePointColumnType.Choice, Required: true, DefaultValue: "General", IsIndexed: true),
                new ColumnSchemaDefinition("Score", SharePointColumnType.Number),
            });
        var existing = new ExistingListSchema(
            "RiskRegister",
            new[]
            {
                new ExistingColumnSchema("Title", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: false),
                new ExistingColumnSchema("Category", SharePointColumnType.Choice, Required: false, DefaultValue: null, IsIndexed: false),
            });

        var plan = engine.BuildPlan(declared, existing);

        Assert.Equal("RiskRegister", plan.DeclaredSchema.ListName);
        Assert.Equal(3, plan.Operations.Count);
        Assert.Contains(plan.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.NoOp &&
            operation.ColumnName == "Title");
        Assert.Contains(plan.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.CreateColumn &&
            operation.ColumnName == "Score" &&
            operation.IsAllowedInApplyNonBreaking);
        Assert.Contains(plan.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.Conflict &&
            operation.ColumnName == "Category" &&
            operation.IsBreaking);
    }

    [Fact]
    public void SchemaDiffEngine_flags_lookup_and_uniqueness_drift_as_conflict()
    {
        var engine = new SchemaDiffEngine();
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v4",
            new[]
            {
                new ColumnSchemaDefinition(
                    "OwnerLookup",
                    SharePointColumnType.Lookup,
                    IsUnique: true,
                    AllowMultipleSelection: true,
                    LookupListId: "lookup-list-new",
                    LookupFieldInternalName: "Title"),
            });
        var existing = new ExistingListSchema(
            "RiskRegister",
            new[]
            {
                new ExistingColumnSchema(
                    "OwnerLookup",
                    SharePointColumnType.Lookup,
                    Required: false,
                    DefaultValue: null,
                    IsIndexed: false,
                    IsUnique: false,
                    AllowMultipleSelection: false,
                    LookupListId: "lookup-list-old",
                    LookupFieldInternalName: "Code"),
            });

        var plan = engine.BuildPlan(declared, existing);

        var operation = Assert.Single(plan.Operations);
        Assert.Equal(SchemaReconciliationOperationType.Conflict, operation.OperationType);
        Assert.True(operation.IsBreaking);
        Assert.Equal("True", operation.Details["isUnique.to"]);
        Assert.Equal("lookup-list-new", operation.Details["lookupListId.to"]);
    }
}
