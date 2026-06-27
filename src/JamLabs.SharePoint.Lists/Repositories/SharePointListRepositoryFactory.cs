using Microsoft.Extensions.Logging;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Repositories;

public sealed class SharePointListRepositoryFactory : ISharePointListRepositoryFactory
{
    private readonly ISharePointConfigurationRegistry _configurationRegistry;
    private readonly IGraphListClientFactory _graphListClientFactory;
    private readonly ILoggerFactory _loggerFactory;
    private readonly SharePointEntityMapper _mapper;

    public SharePointListRepositoryFactory(
        ISharePointConfigurationRegistry configurationRegistry,
        IGraphListClientFactory graphListClientFactory,
        SharePointEntityMapper mapper,
        ILoggerFactory loggerFactory)
    {
        _configurationRegistry = configurationRegistry;
        _graphListClientFactory = graphListClientFactory;
        _mapper = mapper;
        _loggerFactory = loggerFactory;
    }

    public ConfiguredSharePointListRepository<T> Create<T>(string organizationKey)
        where T : class, new()
    {
        var graphClient = _graphListClientFactory.Create(organizationKey);
        var logger = _loggerFactory.CreateLogger<ConfiguredSharePointListRepository<T>>();
        return new ConfiguredSharePointListRepository<T>(organizationKey, graphClient, _mapper, logger);
    }

    public ConfiguredSharePointListRepository<T> CreateDefault<T>()
        where T : class, new()
    {
        var organizationKey = _configurationRegistry.DefaultOrganizationKey
            ?? throw new InvalidOperationException(
                "No default SharePoint organization is configured. Use Create<T>(orgKey) instead.");

        return Create<T>(organizationKey);
    }
}
