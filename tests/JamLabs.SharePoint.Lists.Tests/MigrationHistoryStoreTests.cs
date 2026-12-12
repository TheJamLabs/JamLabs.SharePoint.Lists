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

public sealed class MigrationHistoryStoreTests
{
    [Fact]
    public async Task FileMigrationHistoryStore_persists_entries_across_store_recreation()
    {
        var filePath = Path.Combine(Path.GetTempPath(), $"jamlabs-history-{Guid.NewGuid():N}.json");
        try
        {
            var options = new FileMigrationHistoryStoreOptions
            {
                FilePath = filePath,
                RetentionPolicy = new MigrationHistoryRetentionPolicy(MaxEntriesPerScope: 100, MaxAgeDays: null),
            };
            var storeA = new FileMigrationHistoryStore(options);
            await storeA.AppendAsync(TestHelpers.CreateMigrationEntry("org-a", "RiskRegister", "v1", "v2"), CancellationToken.None);

            var storeB = new FileMigrationHistoryStore(options);
            var history = await storeB.GetHistoryAsync("org-a", "RiskRegister", CancellationToken.None);

            Assert.Single(history);
            Assert.Equal("v2", history[0].ToVersion);
        }
        finally
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    [Fact]
    public async Task FileMigrationHistoryStore_applies_retention_pruning_per_scope()
    {
        var filePath = Path.Combine(Path.GetTempPath(), $"jamlabs-history-{Guid.NewGuid():N}.json");
        try
        {
            var options = new FileMigrationHistoryStoreOptions
            {
                FilePath = filePath,
                RetentionPolicy = new MigrationHistoryRetentionPolicy(MaxEntriesPerScope: 2, MaxAgeDays: null),
            };
            var store = new FileMigrationHistoryStore(options);
            await store.AppendAsync(TestHelpers.CreateMigrationEntry("org-a", "RiskRegister", "v1", "v2"), CancellationToken.None);
            await store.AppendAsync(TestHelpers.CreateMigrationEntry("org-a", "RiskRegister", "v2", "v3"), CancellationToken.None);
            await store.AppendAsync(TestHelpers.CreateMigrationEntry("org-a", "RiskRegister", "v3", "v4"), CancellationToken.None);

            var history = await store.GetHistoryAsync("org-a", "RiskRegister", CancellationToken.None);
            var latest = await store.GetLatestSuccessfulAsync("org-a", "RiskRegister", CancellationToken.None);

            Assert.Equal(2, history.Count);
            Assert.DoesNotContain(history, item => item.ToVersion == "v2");
            Assert.Equal("v4", latest?.ToVersion);
        }
        finally
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    [Fact]
    public async Task FileMigrationHistoryStore_handles_corrupt_json_by_quarantining_file()
    {
        var filePath = Path.Combine(Path.GetTempPath(), $"jamlabs-history-{Guid.NewGuid():N}.json");
        try
        {
            await File.WriteAllTextAsync(filePath, "{this is not json}", CancellationToken.None);
            var options = new FileMigrationHistoryStoreOptions
            {
                FilePath = filePath,
                RetentionPolicy = new MigrationHistoryRetentionPolicy(MaxEntriesPerScope: 50, MaxAgeDays: null),
            };
            var store = new FileMigrationHistoryStore(options);

            var initial = await store.GetHistoryAsync("org-a", "RiskRegister", CancellationToken.None);
            await store.AppendAsync(TestHelpers.CreateMigrationEntry("org-a", "RiskRegister", "v1", "v2"), CancellationToken.None);
            var repaired = await store.GetHistoryAsync("org-a", "RiskRegister", CancellationToken.None);
            var quarantine = Directory.GetFiles(
                Path.GetDirectoryName(filePath)!,
                $"{Path.GetFileName(filePath)}.corrupt-*");

            Assert.Empty(initial);
            Assert.Single(repaired);
            Assert.NotEmpty(quarantine);
        }
        finally
        {
            if (File.Exists(filePath))
            {
                File.Delete(filePath);
            }
        }
    }

    [Fact]
    public async Task GraphMigrationHistoryStore_returns_latest_successful_entry()
    {
        var registry = TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "default-list";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        var responses = new Queue<HttpResponseMessage>(new[]
        {
            new HttpResponseMessage(HttpStatusCode.Created),
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""
                {
                  "value": [
                    {
                      "id": "item-1",
                      "fields": {
                        "OrganizationKey": "org-a",
                        "ListName": "RiskRegister",
                        "ModelName": "RiskRecord",
                        "FromVersion": "v1",
                        "ToVersion": "v2",
                        "ExecutedAt": "2026-06-28T10:00:00.0000000+00:00",
                        "Succeeded": true,
                        "StepsJson": "[]",
                        "WarningsJson": "[]",
                        "ErrorsJson": "[]",
                        "RollbackGuidance": "none"
                      }
                    }
                  ]
                }
                """),
            },
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""
                {
                  "value": [
                    {
                      "id": "item-1",
                      "fields": {
                        "OrganizationKey": "org-a",
                        "ListName": "RiskRegister",
                        "ModelName": "RiskRecord",
                        "FromVersion": "v1",
                        "ToVersion": "v2",
                        "ExecutedAt": "2026-06-28T10:00:00.0000000+00:00",
                        "Succeeded": true,
                        "StepsJson": "[]",
                        "WarningsJson": "[]",
                        "ErrorsJson": "[]",
                        "RollbackGuidance": "none"
                      }
                    }
                  ]
                }
                """),
            },
        });

        var store = new GraphMigrationHistoryStore(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(_ => responses.Dequeue())),
            new GraphMigrationHistoryStoreOptions
            {
                HistoryListId = "history-list",
                RetentionPolicy = new MigrationHistoryRetentionPolicy(MaxEntriesPerScope: 50, MaxAgeDays: null),
            });

        await store.AppendAsync(TestHelpers.CreateMigrationEntry("org-a", "RiskRegister", "v1", "v2"), CancellationToken.None);
        var latest = await store.GetLatestSuccessfulAsync("org-a", "RiskRegister", CancellationToken.None);

        Assert.NotNull(latest);
        Assert.Equal("v2", latest!.ToVersion);
    }

    [Fact]
    public async Task GraphMigrationHistoryStore_prunes_excess_entries_by_retention_policy()
    {
        var registry = TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "default-list";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        var deletedUris = new List<string>();
        var responses = new Queue<HttpResponseMessage>(new[]
        {
            new HttpResponseMessage(HttpStatusCode.Created),
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""
                {
                  "value": [
                    {
                      "id": "item-old",
                      "fields": {
                        "OrganizationKey": "org-a",
                        "ListName": "RiskRegister",
                        "ModelName": "RiskRecord",
                        "FromVersion": "v1",
                        "ToVersion": "v2",
                        "ExecutedAt": "2026-06-28T09:00:00.0000000+00:00",
                        "Succeeded": true,
                        "StepsJson": "[]",
                        "WarningsJson": "[]",
                        "ErrorsJson": "[]",
                        "RollbackGuidance": "none"
                      }
                    },
                    {
                      "id": "item-new",
                      "fields": {
                        "OrganizationKey": "org-a",
                        "ListName": "RiskRegister",
                        "ModelName": "RiskRecord",
                        "FromVersion": "v2",
                        "ToVersion": "v3",
                        "ExecutedAt": "2026-06-28T10:00:00.0000000+00:00",
                        "Succeeded": true,
                        "StepsJson": "[]",
                        "WarningsJson": "[]",
                        "ErrorsJson": "[]",
                        "RollbackGuidance": "none"
                      }
                    }
                  ]
                }
                """),
            },
            new HttpResponseMessage(HttpStatusCode.NoContent),
        });

        var store = new GraphMigrationHistoryStore(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(request =>
            {
                if (request.Method == HttpMethod.Delete)
                {
                    deletedUris.Add(request.RequestUri!.AbsolutePath);
                }

                return responses.Dequeue();
            })),
            new GraphMigrationHistoryStoreOptions
            {
                HistoryListId = "history-list",
                RetentionPolicy = new MigrationHistoryRetentionPolicy(MaxEntriesPerScope: 1, MaxAgeDays: null),
            });

        await store.AppendAsync(TestHelpers.CreateMigrationEntry("org-a", "RiskRegister", "v3", "v4"), CancellationToken.None);

        Assert.Contains(deletedUris, uri => uri.EndsWith("/sites/site/lists/history-list/items/item-old", StringComparison.Ordinal));
    }
}
