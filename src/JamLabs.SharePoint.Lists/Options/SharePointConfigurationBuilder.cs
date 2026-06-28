namespace JamLabs.SharePoint.Lists.Options;

public static class SharePointConfigurationDefaults
{
    public const string DefaultOrganizationKey = "default";
}

public sealed record SharePointTypedListBinding(
    string OrganizationKey,
    string ModelType,
    string ListId,
    string? ListName);

public sealed record SharePointConfigurationSet(
    IReadOnlyDictionary<string, SharePointListOptions> Organizations,
    string? DefaultOrganizationKey,
    IReadOnlyDictionary<string, IReadOnlyDictionary<string, SharePointTypedListBinding>> TypedListBindings);

public sealed class SharePointConfigurationBuilder
{
    private readonly Dictionary<string, SharePointListOptions> _organizations = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<string, Dictionary<string, SharePointTypedListBinding>> _typedListBindings = new(StringComparer.OrdinalIgnoreCase);
    private string? _defaultOrganizationKey;

    public SharePointConfigurationBuilder AddOrganization(
        string organizationKey,
        Action<SharePointListOptions> configure,
        bool isDefault = false)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(organizationKey));
        }

        ArgumentNullException.ThrowIfNull(configure);

        if (_organizations.ContainsKey(organizationKey))
        {
            throw new InvalidOperationException($"Organization '{organizationKey}' is already registered.");
        }

        var options = new SharePointListOptions();
        configure(options);
        _organizations[organizationKey] = options;

        if (isDefault)
        {
            SetDefaultOrganization(organizationKey);
        }

        return this;
    }

    public SharePointConfigurationBuilder AddTypedList<TModel>(
        string organizationKey,
        string listId,
        string? listName = null)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(organizationKey));
        }

        if (string.IsNullOrWhiteSpace(listId))
        {
            throw new ArgumentException("List ID is required.", nameof(listId));
        }

        if (!_organizations.ContainsKey(organizationKey))
        {
            throw new InvalidOperationException(
                $"Organization '{organizationKey}' must be added before typed list bindings are configured.");
        }

        var modelType = typeof(TModel).FullName
            ?? throw new InvalidOperationException("Unable to resolve model type name for typed list binding.");

        var orgBindings = _typedListBindings.GetValueOrDefault(organizationKey);
        if (orgBindings is null)
        {
            orgBindings = new Dictionary<string, SharePointTypedListBinding>(StringComparer.OrdinalIgnoreCase);
            _typedListBindings[organizationKey] = orgBindings;
        }

        if (orgBindings.ContainsKey(modelType))
        {
            throw new InvalidOperationException(
                $"Typed list binding for model '{modelType}' is already configured for organization '{organizationKey}'.");
        }

        orgBindings[modelType] = new SharePointTypedListBinding(organizationKey, modelType, listId, listName);
        return this;
    }

    public SharePointConfigurationBuilder SetDefaultOrganization(string organizationKey)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(organizationKey));
        }

        _defaultOrganizationKey = organizationKey;
        return this;
    }

    public SharePointConfigurationSet Build()
    {
        if (_organizations.Count == 0)
        {
            throw new InvalidOperationException("Register at least one SharePoint organization configuration.");
        }

        var defaultOrganizationKey = _defaultOrganizationKey;
        if (defaultOrganizationKey is null && _organizations.Count == 1)
        {
            defaultOrganizationKey = _organizations.Keys.Single();
        }

        if (defaultOrganizationKey is not null && !_organizations.ContainsKey(defaultOrganizationKey))
        {
            throw new InvalidOperationException(
                $"Default organization '{defaultOrganizationKey}' was not registered.");
        }

        return new SharePointConfigurationSet(
            new Dictionary<string, SharePointListOptions>(_organizations, StringComparer.OrdinalIgnoreCase),
            defaultOrganizationKey,
            _typedListBindings.ToDictionary(
                pair => pair.Key,
                pair => (IReadOnlyDictionary<string, SharePointTypedListBinding>)
                    new Dictionary<string, SharePointTypedListBinding>(pair.Value, StringComparer.OrdinalIgnoreCase),
                StringComparer.OrdinalIgnoreCase));
    }
}
