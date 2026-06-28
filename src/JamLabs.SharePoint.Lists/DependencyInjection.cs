using Microsoft.Extensions.DependencyInjection;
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

        services.AddSingleton(new SharePointListOptionsValidator());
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
        services.AddSingleton<IPermissionValidator, GraphPermissionValidator>();
        services.AddSingleton<IMigrationApprovalPolicy, DenyDestructiveMigrationApprovalPolicy>();
        services.AddSingleton<IMigrationHistoryStore, InMemoryMigrationHistoryStore>();
        services.AddSingleton<IMigrationExecutor, MigrationExecutor>();
        services.AddSingleton<ISchemaDiffEngine, SchemaDiffEngine>();
        services.AddSingleton<GraphSchemaProvisioningAdapter>();
        services.AddSingleton<ISchemaInventoryProvider>(provider => provider.GetRequiredService<GraphSchemaProvisioningAdapter>());
        services.AddSingleton<IProvisioningOperationExecutor>(provider => provider.GetRequiredService<GraphSchemaProvisioningAdapter>());
        services.AddSingleton<IProvisioningOrchestrator, ProvisioningOrchestrator>();
        services.AddSingleton<IGraphAccessTokenProviderFactory, GraphAccessTokenProviderFactory>();
        services.AddSingleton<IGraphListClientFactory, GraphListClientFactory>();
        services.AddSingleton<ISharePointListRepositoryFactory, SharePointListRepositoryFactory>();
        services.AddHttpClient("JamLabs.SharePoint.Lists.Graph");
        services.AddTransient(typeof(SharePointListRepository<>));

        return services;
    }
}
