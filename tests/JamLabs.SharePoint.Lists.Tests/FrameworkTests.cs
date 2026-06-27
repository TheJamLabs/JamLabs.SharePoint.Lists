using System.Net;
using System.Text;
using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Attributes;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Metadata;
using JamLabs.SharePoint.Lists.Monitoring;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Recommendations;
using JamLabs.SharePoint.Lists.Repositories;
using JamLabs.SharePoint.Lists.Sync;
using JamLabs.SharePoint.Lists.Validation;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class FrameworkTests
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

    [Fact]
    public void OptionsValidator_rejects_multiple_credential_sources()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            ClientSecret = "secret",
            CertificateThumbprint = "thumbprint",
        };

        var result = validator.Validate(name: null, options);

        Assert.False(result.Succeeded);
        Assert.NotNull(result.Failures);
        Assert.Contains(result.Failures, failure => failure.Contains("exactly one credential source", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public async Task SyncEngine_uses_last_writer_wins_and_mirrors_missing_items()
    {
        var leftSeed = new[]
        {
            new CustomerRecord { ExternalId = "C-1", Name = "Contoso Old", Region = "EMEA", Modified = DateTimeOffset.Parse("2024-01-01T00:00:00Z") },
            new CustomerRecord { ExternalId = "C-3", Name = "Northwind", Region = "US", Modified = DateTimeOffset.Parse("2024-01-03T00:00:00Z") },
        };
        var rightSeed = new[]
        {
            new CustomerRecord { ExternalId = "C-1", Name = "Contoso New", Region = "EMEA", Modified = DateTimeOffset.Parse("2024-02-01T00:00:00Z") },
            new CustomerRecord { ExternalId = "C-2", Name = "Fabrikam", Region = "APAC", Modified = DateTimeOffset.Parse("2024-01-15T00:00:00Z") },
        };

        var left = new InMemorySyncEndpoint<CustomerRecord>(leftSeed, item => item.ExternalId);
        var right = new InMemorySyncEndpoint<CustomerRecord>(rightSeed, item => item.ExternalId);
        var engine = new SharePointSyncEngine();

        var report = await engine.SynchronizeAsync(
            left,
            right,
            new SyncOptions<CustomerRecord>(
                item => item.ExternalId,
                EqualityComparer: (a, b) => a.ExternalId == b.ExternalId && a.Name == b.Name && a.Region == b.Region && a.Modified == b.Modified,
                ModifiedSelector: item => item.Modified));

        Assert.Single(report.UpdatedLeft);
        Assert.Single(report.AddedToLeft);
        Assert.Single(report.AddedToRight);
        Assert.Single(report.Conflicts);
        Assert.Contains(left.Items, item => item.ExternalId == "C-1" && item.Name == "Contoso New");
        Assert.Contains(left.Items, item => item.ExternalId == "C-2");
        Assert.Contains(right.Items, item => item.ExternalId == "C-3");
    }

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
    public void ExpirationMonitor_aggregates_alerts_per_org()
    {
        var monitor = new ExpirationMonitor(CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.ClientSecret = "secret-a";
                options.ClientSecretExpiresOn = new DateTimeOffset(2026, 7, 1, 0, 0, 0, TimeSpan.Zero);
                options.ExpirationWarningDays = 10;
            });
            builder.AddOrganization("org-b", options =>
            {
                options.TenantId = "tenant-b";
                options.ClientId = "client-b";
                options.SiteId = "site-b";
                options.ListId = "list-b";
                options.ClientSecret = "secret-b";
                options.ClientSecretExpiresOn = new DateTimeOffset(2026, 9, 1, 0, 0, 0, TimeSpan.Zero);
                options.ExpirationWarningDays = 10;
            }, isDefault: true);
        }));

        var alerts = monitor.GetAllAlerts(new DateTimeOffset(2026, 6, 27, 0, 0, 0, TimeSpan.Zero));

        Assert.Single(alerts["org-a"]);
        Assert.Empty(alerts["org-b"]);
    }

    [Fact]
    public void EntraValidator_reports_per_org_secret_expiry_issues()
    {
        var registry = CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.ClientSecret = "secret-a";
            }, isDefault: true);
        });
        var validator = new EntraApplicationConfigurationValidator(registry, new ExpirationMonitor(registry));

        var report = validator.Validate("org-a");

        Assert.Equal("org-a", report.OrganizationKey);
        Assert.Contains(report.Issues, issue => issue.Code == "secret-expiry-missing");
    }

    [Fact]
    public void DependencyInjection_supports_default_and_org_keyed_repositories()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.ClientSecret = "secret-a";
            });

            builder.AddOrganization("org-b", options =>
            {
                options.TenantId = "tenant-b";
                options.ClientId = "client-b";
                options.SiteId = "site-b";
                options.ListId = "list-b";
                options.ClientSecret = "secret-b";
            }, isDefault: true);
        });

        using var provider = services.BuildServiceProvider();
        var defaultRepository = provider.GetRequiredService<SharePointListRepository<CustomerRecord>>();
        var factory = provider.GetRequiredService<ISharePointListRepositoryFactory>();
        var orgARepository = factory.Create<CustomerRecord>("org-a");

        Assert.Equal("org-b", defaultRepository.OrganizationKey);
        Assert.Equal("org-a", orgARepository.OrganizationKey);
    }

    [Fact]
    public void Default_repository_requires_default_org_registration()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.ClientSecret = "secret-a";
            });

            builder.AddOrganization("org-b", options =>
            {
                options.TenantId = "tenant-b";
                options.ClientId = "client-b";
                options.SiteId = "site-b";
                options.ListId = "list-b";
                options.ClientSecret = "secret-b";
            });
        });

        using var provider = services.BuildServiceProvider();

        var exception = Assert.Throws<InvalidOperationException>(
            () => provider.GetRequiredService<SharePointListRepository<CustomerRecord>>());

        Assert.Contains("No default SharePoint organization", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task GraphListClient_returns_items_from_single_page_response()
    {
        var client = CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(_ =>
                new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = CreateJsonContent("""
                    {
                      "value": [
                        {
                          "id": "1",
                          "eTag": "\"etag-1\"",
                          "lastModifiedDateTime": "2026-06-27T00:00:00Z",
                          "fields": {
                            "Title": "One"
                          }
                        }
                      ]
                    }
                    """)
                }));

        var items = await client.GetItemsAsync(CancellationToken.None);

        Assert.Single(items);
        Assert.Equal("1", items[0].ItemId);
        Assert.Equal("One", items[0].Fields["Title"]?.ToString());
    }

    [Fact]
    public async Task GraphListClient_follows_odata_nextLink_until_all_pages_are_read()
    {
        var requests = new List<HttpRequestMessage>();
        var client = CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(request =>
            {
                requests.Add(request);

                if (request.RequestUri!.AbsoluteUri == "https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items?$expand=fields")
                {
                    return new HttpResponseMessage(HttpStatusCode.OK)
                    {
                        Content = CreateJsonContent("""
                        {
                          "@odata.nextLink": "https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items?$skiptoken=page2",
                          "value": [
                            {
                              "id": "1",
                              "eTag": "\"etag-1\"",
                              "lastModifiedDateTime": "2026-06-27T00:00:00Z",
                              "fields": {
                                "Title": "One"
                              }
                            }
                          ]
                        }
                        """)
                    };
                }

                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = CreateJsonContent("""
                    {
                      "value": [
                        {
                          "id": "2",
                          "eTag": "\"etag-2\"",
                          "lastModifiedDateTime": "2026-06-28T00:00:00Z",
                          "fields": {
                            "Title": "Two"
                          }
                        }
                      ]
                    }
                    """)
                };
            }));

        var items = await client.GetItemsAsync(CancellationToken.None);

        Assert.Equal(2, items.Count);
        Assert.Equal(new[] { "1", "2" }, items.Select(item => item.ItemId).ToArray());
        Assert.Equal(2, requests.Count);
        Assert.All(requests, request => Assert.Equal("Bearer", request.Headers.Authorization?.Scheme));
        Assert.All(requests, request => Assert.Equal("token", request.Headers.Authorization?.Parameter));
    }

    private static ISharePointConfigurationRegistry CreateRegistry(Action<SharePointConfigurationBuilder> configure)
    {
        var builder = new SharePointConfigurationBuilder();
        configure(builder);
        return new SharePointConfigurationRegistry(builder.Build(), new SharePointListOptionsValidator());
    }

    private static GraphSharePointListClient CreateGraphListClient(
        IGraphAccessTokenProvider accessTokenProvider,
        HttpMessageHandler handler)
    {
        var httpClient = new HttpClient(handler)
        {
            BaseAddress = new Uri("https://graph.microsoft.com/v1.0/"),
        };

        return new GraphSharePointListClient(
            httpClient,
            new SharePointListOptions
            {
                TenantId = "tenant-a",
                ClientId = "client-a",
                SiteId = "site-a",
                ListId = "list-a",
                ClientSecret = "secret-a",
                BaseUrl = "https://graph.microsoft.com/v1.0",
            },
            accessTokenProvider);
    }

    private static StringContent CreateJsonContent(string json) =>
        new(json, Encoding.UTF8, "application/json");

    private sealed class InMemorySyncEndpoint<T> : ISyncEndpoint<T>
    {
        private readonly Func<T, string> _keySelector;
        private readonly Dictionary<string, T> _items;

        public InMemorySyncEndpoint(IEnumerable<T> seed, Func<T, string> keySelector)
        {
            _keySelector = keySelector;
            _items = seed.ToDictionary(keySelector, StringComparer.OrdinalIgnoreCase);
        }

        public IReadOnlyCollection<T> Items => _items.Values.ToArray();

        public Task<IReadOnlyList<T>> GetAllAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return Task.FromResult<IReadOnlyList<T>>(_items.Values.ToArray());
        }

        public Task<T> UpsertAsync(T item, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            _items[_keySelector(item)] = item;
            return Task.FromResult(item);
        }

        public Task DeleteAsync(T item, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            _items.Remove(_keySelector(item));
            return Task.CompletedTask;
        }
    }

    private sealed class StubGraphAccessTokenProvider : IGraphAccessTokenProvider
    {
        public Task<string> GetAccessTokenAsync(CancellationToken cancellationToken) => Task.FromResult("token");
    }

    private sealed class StubHttpMessageHandler : HttpMessageHandler
    {
        private readonly Func<HttpRequestMessage, HttpResponseMessage> _handler;

        public StubHttpMessageHandler(Func<HttpRequestMessage, HttpResponseMessage> handler)
        {
            _handler = handler;
        }

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var response = _handler(request);
            response.RequestMessage = request;
            return Task.FromResult(response);
        }
    }

    [SharePointList("Customers")]
    private sealed class CustomerRecord
    {
        [SharePointItemId]
        public string? ItemId { get; set; }

        [SharePointETag]
        public string? ETag { get; set; }

        [SharePointModified]
        public DateTimeOffset? Modified { get; set; }

        [SharePointField("ExternalId", IsKey = true, IsIndexed = true, IsFilterable = true)]
        public string ExternalId { get; set; } = string.Empty;

        [SharePointField("Title", IsSortable = true)]
        public string Name { get; set; } = string.Empty;

        [SharePointField("Region", IsFilterable = true)]
        public string Region { get; set; } = string.Empty;
    }
}
