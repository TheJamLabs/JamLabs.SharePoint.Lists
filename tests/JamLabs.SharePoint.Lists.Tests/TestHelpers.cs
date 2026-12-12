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

internal static class TestHelpers
{
    public static GraphDistributedLockProvider CreateGraphLockProvider(HttpMessageHandler handler)
    {
        var registry = TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site-a";
                options.ListId = "default-list";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        return new GraphDistributedLockProvider(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(handler),
            new GraphDistributedLockProviderOptions());
    }

    public static ISharePointConfigurationRegistry CreateRegistry(Action<SharePointConfigurationBuilder> configure)
    {
        var builder = new SharePointConfigurationBuilder();
        configure(builder);
        return new SharePointConfigurationRegistry(builder.Build(), new SharePointListOptionsValidator());
    }

    public static GraphSharePointListClient CreateGraphListClient(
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
            "org-a",
            accessTokenProvider,
            new RecordingMetricsEmitter());
    }

    public static StringContent CreateJsonContent(string json) =>
        new(json, Encoding.UTF8, "application/json");

    public static MigrationHistoryEntry CreateMigrationEntry(
        string organizationKey,
        string listName,
        string fromVersion,
        string toVersion)
    {
        return new MigrationHistoryEntry(
            organizationKey,
            listName,
            "RiskRecord",
            fromVersion,
            toVersion,
            DateTimeOffset.UtcNow,
            Succeeded: true,
            Steps: Array.Empty<MigrationStepResult>(),
            Warnings: Array.Empty<string>(),
            Errors: Array.Empty<string>(),
            RollbackGuidance: "none");
    }
}

internal sealed class InMemorySyncEndpoint<T> : ISyncEndpoint<T>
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

internal sealed class StubGraphAccessTokenProvider : IGraphAccessTokenProvider
{
    public Task<string> GetAccessTokenAsync(CancellationToken cancellationToken) => Task.FromResult("token");
}

internal sealed class StubHttpMessageHandler : HttpMessageHandler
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

internal sealed class StaticSchemaInventoryProvider : ISchemaInventoryProvider
{
    private readonly ExistingListSchema? _schema;

    public StaticSchemaInventoryProvider(ExistingListSchema? schema)
    {
        _schema = schema;
    }

    public Task<ExistingListSchema?> GetCurrentSchemaAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken,
        string? listId,
        bool enableNameFallback)
    {
        _ = organizationKey;
        _ = listName;
        _ = listId;
        _ = enableNameFallback;
        cancellationToken.ThrowIfCancellationRequested();
        return Task.FromResult(_schema);
    }
}

internal sealed class RecordingProvisioningOperationExecutor : IProvisioningOperationExecutor
{
    private int _correlationCounter;

    public List<SchemaReconciliationOperation> ExecutedOperations { get; } = new();

    public Task<ProvisioningExecutionOutcome> ExecuteAsync(
        string organizationKey,
        SchemaReconciliationOperation operation,
        CancellationToken cancellationToken,
        string? listId,
        bool enableNameFallback)
    {
        _ = organizationKey;
        _ = listId;
        _ = enableNameFallback;
        cancellationToken.ThrowIfCancellationRequested();
        ExecutedOperations.Add(operation);
        _correlationCounter++;

        return Task.FromResult(new ProvisioningExecutionOutcome(
            ProvisioningOperationStatus.Applied,
            $"corr-{_correlationCounter}",
            "Applied in test executor."));
    }
}

internal sealed class StubDistributedLockProvider : IDistributedLockProvider
{
    private readonly DistributedLockOutcome _outcome;
    private readonly string _message;

    public StubDistributedLockProvider(DistributedLockOutcome outcome, string message)
    {
        _outcome = outcome;
        _message = message;
    }

    public Task<IDistributedLockHandle> AcquireAsync(
        DistributedLockRequest request,
        CancellationToken cancellationToken)
    {
        _ = request;
        cancellationToken.ThrowIfCancellationRequested();
        return Task.FromResult<IDistributedLockHandle>(new StubDistributedLockHandle(_outcome, _message));
    }
}

internal sealed class StubDistributedLockHandle : IDistributedLockHandle
{
    public StubDistributedLockHandle(DistributedLockOutcome outcome, string message)
    {
        Outcome = outcome;
        Message = message;
    }

    public DistributedLockOutcome Outcome { get; }

    public string? OwnerId => null;

    public string? Message { get; }

    public ValueTask DisposeAsync() => ValueTask.CompletedTask;
}

internal sealed class AllowAllMigrationApprovalPolicy : IMigrationApprovalPolicy
{
    public ValueTask<bool> ApproveAsync(
        SchemaMigrationContext context,
        SchemaMigrationStep step,
        CancellationToken cancellationToken)
    {
        _ = context;
        _ = step;
        cancellationToken.ThrowIfCancellationRequested();
        return ValueTask.FromResult(true);
    }
}

internal sealed class StubTokenFactory : IGraphAccessTokenProviderFactory
{
    public IGraphAccessTokenProvider Create(string organizationKey)
    {
        _ = organizationKey;
        return new StubGraphAccessTokenProvider();
    }
}

internal sealed class FailingTokenFactory : IGraphAccessTokenProviderFactory
{
    public IGraphAccessTokenProvider Create(string organizationKey)
    {
        _ = organizationKey;
        return new FailingGraphAccessTokenProvider();
    }
}

internal sealed class FailingGraphAccessTokenProvider : IGraphAccessTokenProvider
{
    public Task<string> GetAccessTokenAsync(CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        throw new InvalidOperationException("simulated token acquisition failure");
    }
}

internal sealed class UnauthorizedTokenFactory : IGraphAccessTokenProviderFactory
{
    public IGraphAccessTokenProvider Create(string organizationKey)
    {
        _ = organizationKey;
        return new UnauthorizedGraphAccessTokenProvider();
    }
}

internal sealed class UnauthorizedGraphAccessTokenProvider : IGraphAccessTokenProvider
{
    public Task<string> GetAccessTokenAsync(CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        throw new UnauthorizedAccessException("simulated unauthorized token failure");
    }
}

internal sealed class StubHttpClientFactory : IHttpClientFactory
{
    private readonly HttpMessageHandler _handler;

    public StubHttpClientFactory(HttpMessageHandler handler)
    {
        _handler = handler;
    }

    public HttpClient CreateClient(string name)
    {
        _ = name;
        return new HttpClient(_handler, disposeHandler: false)
        {
            BaseAddress = new Uri("https://graph.microsoft.com/v1.0/"),
        };
    }
}

internal sealed class RecordingDiagnosticsEmitter : IDiagnosticsEmitter
{
    public List<DiagnosticsEvent> Events { get; } = new();

    public ValueTask EmitAsync(DiagnosticsEvent diagnosticsEvent, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        Events.Add(diagnosticsEvent);
        return ValueTask.CompletedTask;
    }
}

internal sealed class RecordingMetricsEmitter : IMetricsEmitter
{
    public List<GraphRequestMetric> GraphRequests { get; } = new();

    public List<ProvisioningDriftMetric> ProvisioningDrifts { get; } = new();

    public List<MigrationOutcomeMetric> MigrationOutcomes { get; } = new();

    public ValueTask EmitGraphRequestAsync(GraphRequestMetric metric, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        GraphRequests.Add(metric);
        return ValueTask.CompletedTask;
    }

    public ValueTask EmitProvisioningDriftAsync(ProvisioningDriftMetric metric, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ProvisioningDrifts.Add(metric);
        return ValueTask.CompletedTask;
    }

    public ValueTask EmitMigrationOutcomeAsync(MigrationOutcomeMetric metric, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        MigrationOutcomes.Add(metric);
        return ValueTask.CompletedTask;
    }
}

[SharePointList("Customers")]
internal sealed class CustomerRecord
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

[SharePointList("Audits")]
internal sealed class AuditRecord
{
    [SharePointItemId]
    public string? ItemId { get; set; }

    [SharePointField("Title")]
    public string Title { get; set; } = string.Empty;
}
