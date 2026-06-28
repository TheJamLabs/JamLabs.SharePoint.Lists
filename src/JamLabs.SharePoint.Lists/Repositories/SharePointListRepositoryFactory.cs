using Microsoft.Extensions.Logging;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Metadata;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Repositories;

public sealed class SharePointListRepositoryFactory : ISharePointListRepositoryFactory
{
    private readonly ISharePointConfigurationRegistry _configurationRegistry;
    private readonly IGraphListClientFactory _graphListClientFactory;
    private readonly ILoggerFactory _loggerFactory;
    private readonly SharePointEntityMapper _mapper;
    private readonly SharePointModelMetadataProvider _metadataProvider;
    private readonly IDiagnosticsEmitter _diagnosticsEmitter;

    public SharePointListRepositoryFactory(
        ISharePointConfigurationRegistry configurationRegistry,
        IGraphListClientFactory graphListClientFactory,
        SharePointModelMetadataProvider metadataProvider,
        IDiagnosticsEmitter diagnosticsEmitter,
        SharePointEntityMapper mapper,
        ILoggerFactory loggerFactory)
    {
        _configurationRegistry = configurationRegistry;
        _graphListClientFactory = graphListClientFactory;
        _metadataProvider = metadataProvider;
        _diagnosticsEmitter = diagnosticsEmitter;
        _mapper = mapper;
        _loggerFactory = loggerFactory;
    }

    public ConfiguredSharePointListRepository<T> Create<T>(string organizationKey)
        where T : class, new()
    {
        var listId = ResolveListId<T>(organizationKey);
        var graphClient = _graphListClientFactory.Create(organizationKey, listId);
        var logger = _loggerFactory.CreateLogger<ConfiguredSharePointListRepository<T>>();
        return new ConfiguredSharePointListRepository<T>(organizationKey, listId, graphClient, _mapper, _diagnosticsEmitter, logger);
    }

    public ConfiguredSharePointListRepository<T> Create<T>(string organizationKey, string listIdOverride)
        where T : class, new()
    {
        if (string.IsNullOrWhiteSpace(listIdOverride))
        {
            throw new ArgumentException("List ID override is required.", nameof(listIdOverride));
        }

        var graphClient = _graphListClientFactory.Create(organizationKey, listIdOverride);
        var logger = _loggerFactory.CreateLogger<ConfiguredSharePointListRepository<T>>();
        return new ConfiguredSharePointListRepository<T>(organizationKey, listIdOverride, graphClient, _mapper, _diagnosticsEmitter, logger);
    }

    public ConfiguredSharePointListRepository<T> CreateDefault<T>()
        where T : class, new()
    {
        var organizationKey = _configurationRegistry.DefaultOrganizationKey
            ?? throw new InvalidOperationException(
                "No default SharePoint organization is configured. Use Create<T>(orgKey) instead.");

        return Create<T>(organizationKey);
    }

    private string ResolveListId<T>(string organizationKey)
        where T : class, new()
    {
        if (_configurationRegistry.TryGetTypedListBinding(organizationKey, typeof(T), out var binding))
        {
            return binding.ListId;
        }

        _ = _metadataProvider.GetMetadata<T>();
        return _configurationRegistry.GetListIdForModel(organizationKey, typeof(T));
    }
}
