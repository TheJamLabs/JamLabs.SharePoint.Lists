namespace JamLabs.SharePoint.Lists.Repositories;

public interface ISharePointListRepositoryFactory
{
    ConfiguredSharePointListRepository<T> Create<T>(string organizationKey)
        where T : class, new();

    ConfiguredSharePointListRepository<T> CreateDefault<T>()
        where T : class, new();
}
