using System.Collections.Concurrent;
using System.Reflection;
using JamLabs.SharePoint.Lists.Attributes;

namespace JamLabs.SharePoint.Lists.Metadata;

public sealed class SharePointModelMetadataProvider
{
    private readonly ConcurrentDictionary<Type, SharePointModelMetadata> _cache = new();

    public SharePointModelMetadata GetMetadata<T>() => GetMetadata(typeof(T));

    public SharePointModelMetadata GetMetadata(Type modelType) => _cache.GetOrAdd(modelType, CreateMetadata);

    public string GetKey<T>(T item)
    {
        ArgumentNullException.ThrowIfNull(item);

        var metadata = GetMetadata(typeof(T));
        var segments = metadata.KeyFields.Select(field =>
        {
            var value = field.Property.GetValue(item);
            return value?.ToString() ?? string.Empty;
        });

        return string.Join("::", segments);
    }

    private static SharePointModelMetadata CreateMetadata(Type modelType)
    {
        var listAttribute = modelType.GetCustomAttribute<SharePointListAttribute>();
        if (listAttribute is null)
        {
            throw new InvalidOperationException($"Model '{modelType.FullName}' must declare [SharePointList].");
        }

        var fields = new List<SharePointFieldMetadata>();
        PropertyInfo? itemIdProperty = null;
        PropertyInfo? eTagProperty = null;
        PropertyInfo? modifiedProperty = null;

        foreach (var property in modelType.GetProperties(BindingFlags.Instance | BindingFlags.Public))
        {
            var fieldAttribute = property.GetCustomAttribute<SharePointFieldAttribute>();
            if (fieldAttribute is not null)
            {
                fields.Add(new SharePointFieldMetadata(
                    property,
                    fieldAttribute.FieldName,
                    fieldAttribute.IsKey,
                    fieldAttribute.IsIndexed,
                    fieldAttribute.IsFilterable,
                    fieldAttribute.IsSortable));
            }

            if (property.IsDefined(typeof(SharePointItemIdAttribute)))
            {
                itemIdProperty = EnsureSingleSpecialProperty(itemIdProperty, property, nameof(SharePointItemIdAttribute));
            }

            if (property.IsDefined(typeof(SharePointETagAttribute)))
            {
                eTagProperty = EnsureSingleSpecialProperty(eTagProperty, property, nameof(SharePointETagAttribute));
            }

            if (property.IsDefined(typeof(SharePointModifiedAttribute)))
            {
                modifiedProperty = EnsureSingleSpecialProperty(modifiedProperty, property, nameof(SharePointModifiedAttribute));
            }
        }

        if (fields.Count == 0)
        {
            throw new InvalidOperationException($"Model '{modelType.FullName}' must declare at least one [SharePointField].");
        }

        var duplicateField = fields
            .GroupBy(field => field.FieldName, StringComparer.OrdinalIgnoreCase)
            .FirstOrDefault(group => group.Count() > 1);
        if (duplicateField is not null)
        {
            throw new InvalidOperationException(
                $"Model '{modelType.FullName}' contains duplicate field mapping for '{duplicateField.Key}'.");
        }

        var keyFields = fields.Where(field => field.IsKey).ToArray();
        if (keyFields.Length == 0)
        {
            throw new InvalidOperationException($"Model '{modelType.FullName}' must designate at least one key field.");
        }

        return new SharePointModelMetadata(
            modelType,
            listAttribute.ListName,
            fields,
            keyFields,
            itemIdProperty,
            eTagProperty,
            modifiedProperty);
    }

    private static PropertyInfo EnsureSingleSpecialProperty(PropertyInfo? existing, PropertyInfo candidate, string attributeName)
    {
        if (existing is not null)
        {
            throw new InvalidOperationException(
                $"Only one property can use [{attributeName}] on model '{candidate.DeclaringType?.FullName}'.");
        }

        return candidate;
    }
}
