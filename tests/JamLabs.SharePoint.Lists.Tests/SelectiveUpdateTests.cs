using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Metadata;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class SelectiveUpdateTests
{
    private static SharePointEntityMapper CreateMapper() =>
        new(new SharePointModelMetadataProvider());

    [Fact]
    public void ToDocument_selective_writes_only_named_fields()
    {
        var mapper = CreateMapper();
        var record = new CustomerRecord
        {
            ItemId = "1",
            ETag = "\"etag-1\"",
            ExternalId = "TICKET-1",
            Name = "Old name",
            Region = "Old region",
        };

        var document = mapper.ToDocument(record, new[] { "Title" });

        Assert.Equal("1", document.ItemId);
        Assert.Equal("\"etag-1\"", document.ETag);
        Assert.True(document.Fields.ContainsKey("Title"));
        Assert.False(document.Fields.ContainsKey("ExternalId"));
        Assert.False(document.Fields.ContainsKey("Region"));
    }

    [Fact]
    public void ToDocument_selective_matches_field_names_case_insensitively()
    {
        var mapper = CreateMapper();
        var record = new CustomerRecord { ExternalId = "TICKET-1", Name = "Name", Region = "Region" };

        var document = mapper.ToDocument(record, new[] { "title" });

        Assert.True(document.Fields.ContainsKey("Title"));
        Assert.Equal(1, document.Fields.Count);
    }

    [Fact]
    public void ToDocument_selective_throws_on_empty_changed_set()
    {
        var mapper = CreateMapper();
        var record = new CustomerRecord { ExternalId = "TICKET-1" };

        Assert.Throws<ArgumentException>(
            () => mapper.ToDocument(record, Array.Empty<string>()));
    }

    [Fact]
    public void ToDocument_selective_ignores_unknown_field_names()
    {
        var mapper = CreateMapper();
        var record = new CustomerRecord { ExternalId = "TICKET-1", Name = "Name" };

        var document = mapper.ToDocument(record, new[] { "Title", "DoesNotExist" });

        Assert.True(document.Fields.ContainsKey("Title"));
        Assert.False(document.Fields.ContainsKey("DoesNotExist"));
        Assert.Single(document.Fields);
    }

    [Fact]
    public void ToDocument_full_unchanged_writes_every_mapped_field()
    {
        var mapper = CreateMapper();
        var record = new CustomerRecord { ExternalId = "TICKET-1", Name = "Name", Region = "Region" };

        var document = mapper.ToDocument(record);

        Assert.Equal(3, document.Fields.Count);
        Assert.True(document.Fields.ContainsKey("ExternalId"));
        Assert.True(document.Fields.ContainsKey("Title"));
        Assert.True(document.Fields.ContainsKey("Region"));
    }
}