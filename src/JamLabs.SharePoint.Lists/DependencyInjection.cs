using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Coordination;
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
using JamLabs.SharePoint.Lists.Validation;

namespace JamLabs.SharePoint.Lists;

public static class DependencyInjection
{
    public static IServiceCollection AddJamLabsSharePointLists(
        this IServiceCollection services,
        Action<SharePointListOptions> configure)
    {
        ArgumentNullException.ThrowIfNull(services);
        ArgumentNullException.ThrowIfNull(configure);

        return services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization(
                SharePointConfigurationDefaults.DefaultOrganizationKey,
                configure,
                isDefault: true);
        });
    }

    public static IServiceCollection AddJamLabsSharePointLists(
        this IServiceCollection services,
        Action<SharePointConfigurationBuilder> configure)
    {
        ArgumentNullException.ThrowIfNull(services);
        ArgumentNullException.ThrowIfNull(configure);

        var builder = new SharePointConfigurationBuilder();
        configure(builder);
        var configurationSet = builder.Build();

        services.AddSingleton<SharePointListOptionsValidator>();
        services.AddSingleton<ISharePointConfigurationRegistry>(provider =>
            new SharePointConfigurationRegistry(
                configurationSet,
                provider.GetRequiredService<SharePointListOptionsValidator>()));
        services.AddSingleton<SharePointModelMetadataProvider>();
        services.AddSingleton<SharePointEntityMapper>();
        services.AddSingleton<ExpirationMonitor>();
        services.AddSingleton<EntraApplicationConfigurationValidator>();
        services.AddSingleton<Recommendations.IndexRecommendationService>();
        services.AddSingleton<Sync.SharePointSyncEngine>();
        services.AddSingleton<IDiagnosticsEmitter, StructuredLoggerDiagnosticsEmitter>();
        services.AddSingleton<IMetricsEmitter, NoOpMetricsEmitter>();
        services.AddSingleton(new FileDistributedLockProviderOptions());
        services.AddSingleton(new GraphDistributedLockProviderOptions());
        services.AddSingleton<GraphDistributedLockProvider>();
        services.AddSingleton<IDistributedLockProvider, FileDistributedLockProvider>();
        services.AddSingleton<IOperationalStatusStore, InMemoryOperationalStatusStore>();
        services.AddSingleton<IOperationalStatusReporter>(provider => provider.GetRequiredService<IOperationalStatusStore>());
        services.AddSingleton<IPermissionValidator, GraphPermissionValidator>();
        services.AddSingleton<IAggregatePermissionValidator>(provider => (GraphPermissionValidator)provider.GetRequiredService<IPermissionValidator>());
        services.AddSingleton<IMigrationApprovalPolicy, DenyDestructiveMigrationApprovalPolicy>();
        services.AddSingleton(new FileMigrationHistoryStoreOptions());
        services.AddSingleton(new GraphMigrationHistoryStoreOptions());
        services.AddSingleton<GraphMigrationHistoryStore>();
        services.AddSingleton<IMigrationHistoryStore, FileMigrationHistoryStore>();
        services.AddSingleton<IMigrationExecutor, MigrationExecutor>();
        services.AddSingleton<IMigrationPlanRegistry, InMemoryMigrationPlanRegistry>();
        services.AddSingleton<IMigrationPlanResolver, MigrationPlanResolver>();
        services.AddSingleton<IMigrationTargetExecutor, MigrationTargetExecutor>();
        services.AddSingleton<ISchemaDiffEngine, SchemaDiffEngine>();
        services.AddSingleton<GraphSchemaProvisioningAdapter>();
        services.AddSingleton<ISchemaInventoryProvider>(provider => provider.GetRequiredService<GraphSchemaProvisioningAdapter>());
        services.AddSingleton<IProvisioningOperationExecutor>(provider => provider.GetRequiredService<GraphSchemaProvisioningAdapter>());
        services.AddSingleton<IProvisioningOrchestrator, ProvisioningOrchestrator>();
        services.AddSingleton<IGraphAccessTokenProviderFactory, GraphAccessTokenProviderFactory>();
        services.AddSingleton<IGraphListClientFactory, GraphListClientFactory>();
        services.AddSingleton<ISharePointListRepositoryFactory, SharePointListRepositoryFactory>();
        services.AddStandardGraphResilienceHandler();
        services.AddTransient(typeof(SharePointListRepository<>));

        return services;
    }

    public static IServiceCollection UseGraphMigrationHistoryStore(
        this IServiceCollection services,
        Action<GraphMigrationHistoryStoreOptions>? configure = null)
    {
        ArgumentNullException.ThrowIfNull(services);

        if (configure is not null)
        {
            services.Replace(ServiceDescriptor.Singleton<GraphMigrationHistoryStoreOptions>(provider =>
            {
                var options = new GraphMigrationHistoryStoreOptions();
                configure(options);
                return options;
            }));
        }

        services.Replace(ServiceDescriptor.Singleton<IMigrationHistoryStore, GraphMigrationHistoryStore>());
        return services;
    }

    public static IServiceCollection UseGraphDistributedLockProvider(
        this IServiceCollection services,
        Action<GraphDistributedLockProviderOptions>? configure = null)
    {
        ArgumentNullException.ThrowIfNull(services);

        if (configure is not null)
        {
            services.Replace(ServiceDescriptor.Singleton<GraphDistributedLockProviderOptions>(_ =>
            {
                var options = new GraphDistributedLockProviderOptions();
                configure(options);
                return options;
            }));
        }

        services.Replace(ServiceDescriptor.Singleton<IDistributedLockProvider, GraphDistributedLockProvider>());
        return services;
    }

    /// <summary>
    /// Registers an external Graph access-token provider (ADR-0009, R7). Organizations
    /// configured with <c>TokensSuppliedExternally = true</c> obtain tokens through the
    /// supplied factory instead of building a credential from the options.
    /// </summary>
    public static IServiceCollection UseExternalGraphAccessTokenProvider(
        this IServiceCollection services,
        Func<string, IGraphAccessTokenProvider> providerFactory)
    {
        ArgumentNullException.ThrowIfNull(services);
        ArgumentNullException.ThrowIfNull(providerFactory);

        services.Replace(ServiceDescriptor.Singleton<IGraphAccessTokenProviderFactory>(provider =>
            new GraphAccessTokenProviderFactory(
                provider.GetRequiredService<ISharePointConfigurationRegistry>(),
                providerFactory)));
        return services;
    }
}
