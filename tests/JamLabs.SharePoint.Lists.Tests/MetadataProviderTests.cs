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

public sealed class MetadataProviderTests
{
    [Fact]
    public void MetadataProvider_discovers_model_shape()
    {
        var provider = new SharePointModelMetadataProvider();

        var metadata = provider.GetMetadata<CustomerRecord>();

        Assert.Equal("Customers", metadata.ListName);
        Assert.Single(metadata.KeyFields);
        Assert.Equal("ExternalId", metadata.KeyFields[0].FieldName);
        Assert.NotNull(metadata.ItemIdProperty);
        Assert.NotNull(metadata.ETagProperty);
        Assert.NotNull(metadata.ModifiedProperty);
    }
}
