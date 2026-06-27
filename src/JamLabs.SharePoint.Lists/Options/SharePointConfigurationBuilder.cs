namespace JamLabs.SharePoint.Lists.Options;

public static class SharePointConfigurationDefaults
{
    public const string DefaultOrganizationKey = "default";
}

public sealed record SharePointConfigurationSet(
    IReadOnlyDictionary<string, SharePointListOptions> Organizations,
    string? DefaultOrganizationKey);

public sealed class SharePointConfigurationBuilder
{
    private readonly Dictionary<string, SharePointListOptions> _organizations = new(StringComparer.OrdinalIgnoreCase);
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
            defaultOrganizationKey);
    }
}
