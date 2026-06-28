namespace JamLabs.SharePoint.Lists.Options;

public interface ISharePointConfigurationRegistry
{
    string? DefaultOrganizationKey { get; }

    IReadOnlyCollection<string> OrganizationKeys { get; }

    SharePointListOptions Get(string organizationKey);

    SharePointListOptions GetDefault();

    IReadOnlyDictionary<string, SharePointListOptions> GetAll();

    bool TryGet(string organizationKey, out SharePointListOptions options);

    string GetListIdForModel(string organizationKey, Type modelType);

    bool TryGetTypedListBinding(string organizationKey, Type modelType, out SharePointTypedListBinding binding);

    IReadOnlyList<SharePointTypedListBinding> GetTypedListBindings(string organizationKey);
}
