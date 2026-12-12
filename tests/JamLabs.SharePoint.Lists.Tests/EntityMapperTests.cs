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

public sealed class EntityMapperTests
{
    [Fact]
    public void EntityMapper_round_trips_document_and_entity()
    {
        var provider = new SharePointModelMetadataProvider();
        var mapper = new SharePointEntityMapper(provider);
        var modified = DateTimeOffset.UtcNow;
        var document = new SharePointListItemDocument(
            "15",
            "\"etag\"",
            modified,
            new Dictionary<string, object?>
            {
                ["ExternalId"] = "C-42",
                ["Title"] = "Contoso",
                ["Region"] = "EMEA",
            });

        var entity = mapper.FromDocument<CustomerRecord>(document);
        var roundTrip = mapper.ToDocument(entity);

        Assert.Equal("15", entity.ItemId);
        Assert.Equal("\"etag\"", entity.ETag);
        Assert.Equal(modified, entity.Modified);
        Assert.Equal("Contoso", entity.Name);
        Assert.Equal("EMEA", entity.Region);
        Assert.Equal("C-42", roundTrip.Fields["ExternalId"]);
        Assert.Equal("Contoso", roundTrip.Fields["Title"]);
        Assert.Equal("EMEA", roundTrip.Fields["Region"]);
    }
}
