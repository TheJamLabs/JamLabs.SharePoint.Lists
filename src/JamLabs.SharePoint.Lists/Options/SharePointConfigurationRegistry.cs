using Microsoft.Extensions.Options;
using JamLabs.SharePoint.Lists.Validation;

namespace JamLabs.SharePoint.Lists.Options;

public sealed class SharePointConfigurationRegistry : ISharePointConfigurationRegistry
{
    private readonly IReadOnlyDictionary<string, SharePointListOptions> _organizations;
    private readonly IReadOnlyDictionary<string, IReadOnlyDictionary<string, SharePointTypedListBinding>> _typedListBindings;

    public SharePointConfigurationRegistry(
        SharePointConfigurationSet configurationSet,
        SharePointListOptionsValidator validator)
    {
        ArgumentNullException.ThrowIfNull(configurationSet);
        ArgumentNullException.ThrowIfNull(validator);

        var validatedOrganizations = new Dictionary<string, SharePointListOptions>(StringComparer.OrdinalIgnoreCase);
        foreach (var pair in configurationSet.Organizations)
        {
            var validation = validator.Validate(pair.Key, pair.Value);
            if (validation.Failed)
            {
                throw new OptionsValidationException(
                    pair.Key,
                    typeof(SharePointListOptions),
                    validation.Failures);
            }

            validatedOrganizations[pair.Key] = pair.Value;
        }

        _organizations = validatedOrganizations;
        _typedListBindings = configurationSet.TypedListBindings;
        DefaultOrganizationKey = configurationSet.DefaultOrganizationKey;
    }

    public string? DefaultOrganizationKey { get; }

    public IReadOnlyCollection<string> OrganizationKeys => _organizations.Keys.ToArray();

    public SharePointListOptions Get(string organizationKey)
    {
        if (TryGet(organizationKey, out var options))
        {
            return options;
        }

        throw new InvalidOperationException(
            $"SharePoint organization '{organizationKey}' is not registered.");
    }

    public SharePointListOptions GetDefault()
    {
        if (DefaultOrganizationKey is null)
        {
            throw new InvalidOperationException(
                "No default SharePoint organization is configured. Set a default organization or resolve repositories by org key.");
        }

        return Get(DefaultOrganizationKey);
    }

    public IReadOnlyDictionary<string, SharePointListOptions> GetAll() => _organizations;

    public bool TryGet(string organizationKey, out SharePointListOptions options)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            options = default!;
            return false;
        }

        return _organizations.TryGetValue(organizationKey, out options!);
    }

    public string GetListIdForModel(string organizationKey, Type modelType)
    {
        if (TryGetTypedListBinding(organizationKey, modelType, out var binding))
        {
            return binding.ListId;
        }

        return Get(organizationKey).ListId;
    }

    public bool TryGetTypedListBinding(string organizationKey, Type modelType, out SharePointTypedListBinding binding)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            binding = default!;
            return false;
        }

        var modelTypeName = modelType.FullName;
        if (string.IsNullOrWhiteSpace(modelTypeName))
        {
            binding = default!;
            return false;
        }

        if (!_typedListBindings.TryGetValue(organizationKey, out var orgBindings))
        {
            binding = default!;
            return false;
        }

        return orgBindings.TryGetValue(modelTypeName, out binding!);
    }

    public IReadOnlyList<SharePointTypedListBinding> GetTypedListBindings(string organizationKey)
    {
        if (!_typedListBindings.TryGetValue(organizationKey, out var bindings))
        {
            return Array.Empty<SharePointTypedListBinding>();
        }

        return bindings.Values
            .OrderBy(binding => binding.ModelType, StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }
}
