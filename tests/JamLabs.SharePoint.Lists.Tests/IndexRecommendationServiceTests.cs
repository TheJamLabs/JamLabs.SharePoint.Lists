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

public sealed class IndexRecommendationServiceTests
{
    [Fact]
    public void IndexRecommendationService_ranks_non_indexed_query_hotspots()
    {
        var service = new IndexRecommendationService(new SharePointModelMetadataProvider());

        var recommendations = service.RecommendFor<CustomerRecord>(
            new[]
            {
                new SharePointQueryObservation("Region", UsedForFilter: true, Occurrences: 4),
                new SharePointQueryObservation("Title", UsedForSort: true, Occurrences: 2),
                new SharePointQueryObservation("ExternalId", UsedForFilter: true, Occurrences: 10),
            });

        Assert.Equal(2, recommendations.Count);
        Assert.Equal("Region", recommendations[0].FieldName);
        Assert.DoesNotContain(recommendations, recommendation => recommendation.FieldName == "ExternalId");
    }

    [Fact]
    public void IndexRecommendationService_detects_index_drift_and_noncompliant_query_patterns()
    {
        var service = new IndexRecommendationService(new SharePointModelMetadataProvider());
        var currentSchema = new ExistingListSchema(
            "Customers",
            new[]
            {
                new ExistingColumnSchema("Title", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: false),
                new ExistingColumnSchema("ExternalId", SharePointColumnType.Text, Required: true, DefaultValue: null, IsIndexed: false),
                new ExistingColumnSchema("LegacyCode", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: true),
            });
        var observations = new[]
        {
            new SharePointQueryObservation("Region", UsedForFilter: true, Occurrences: 6),
            new SharePointQueryObservation("Title", UsedForSort: true, Occurrences: 1),
        };

        var findings = service.AnalyzeDriftFor<CustomerRecord>(currentSchema, observations);

        Assert.Contains(findings, finding => finding.Kind == IndexDriftKind.MissingIndex && finding.FieldName == "ExternalId");
        Assert.Contains(findings, finding => finding.Kind == IndexDriftKind.StaleIndex && finding.FieldName == "LegacyCode");
        Assert.Contains(findings, finding => finding.Kind == IndexDriftKind.NonCompliantQueryPattern && finding.FieldName == "Region");
    }
}
