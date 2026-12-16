using System.Globalization;
using System.Text.Json;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Metadata;

namespace JamLabs.SharePoint.Lists.Mapping;

public sealed class SharePointEntityMapper
{
    private readonly SharePointModelMetadataProvider _metadataProvider;

    public SharePointEntityMapper(SharePointModelMetadataProvider metadataProvider)
    {
        _metadataProvider = metadataProvider;
    }

    public T FromDocument<T>(SharePointListItemDocument document)
        where T : class, new()
    {
        ArgumentNullException.ThrowIfNull(document);

        var metadata = _metadataProvider.GetMetadata<T>();
        var entity = new T();

        if (metadata.ItemIdProperty is not null)
        {
            metadata.ItemIdProperty.SetValue(entity, ConvertSpecialValue(document.ItemId, metadata.ItemIdProperty.PropertyType));
        }

        if (metadata.ETagProperty is not null)
        {
            metadata.ETagProperty.SetValue(entity, ConvertSpecialValue(document.ETag, metadata.ETagProperty.PropertyType));
        }

        if (metadata.ModifiedProperty is not null)
        {
            metadata.ModifiedProperty.SetValue(entity, ConvertSpecialValue(document.Modified, metadata.ModifiedProperty.PropertyType));
        }

        foreach (var field in metadata.Fields)
        {
            if (!document.Fields.TryGetValue(field.FieldName, out var rawValue))
            {
                continue;
            }

            var converted = ConvertValue(rawValue, field.Property.PropertyType);
            if (converted is null && field.Property.PropertyType.IsValueType && Nullable.GetUnderlyingType(field.Property.PropertyType) is null)
            {
                continue;
            }

            field.Property.SetValue(entity, converted);
        }

        return entity;
    }

    public SharePointListItemDocument ToDocument<T>(T entity)
    {
        ArgumentNullException.ThrowIfNull(entity);

        var metadata = _metadataProvider.GetMetadata<T>();
        var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);

        foreach (var field in metadata.Fields)
        {
            fields[field.FieldName] = ConvertForTransport(field.Property.GetValue(entity));
        }

        return new SharePointListItemDocument(
            metadata.ItemIdProperty?.GetValue(entity)?.ToString(),
            metadata.ETagProperty?.GetValue(entity)?.ToString(),
            TryGetDateTimeOffset(metadata.ModifiedProperty?.GetValue(entity)),
            fields);
    }

    /// <summary>
    /// Maps only the named fields (ADR-0009). Special properties (ItemId, ETag,
    /// Modified) are always carried when present. An empty set throws
    /// <see cref="ArgumentException"/>; names that do not map to a
    /// <c>[SharePointField]</c> on <typeparamref name="T"/> are ignored.
    /// </summary>
    public SharePointListItemDocument ToDocument<T>(T entity, IReadOnlyCollection<string> changedFieldNames)
        where T : class, new()
    {
        ArgumentNullException.ThrowIfNull(entity);
        ArgumentNullException.ThrowIfNull(changedFieldNames);
        if (changedFieldNames.Count == 0)
        {
            throw new ArgumentException("At least one changed field name is required for a selective update.", nameof(changedFieldNames));
        }

        var metadata = _metadataProvider.GetMetadata<T>();
        var fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
        var changed = new HashSet<string>(changedFieldNames, StringComparer.OrdinalIgnoreCase);

        foreach (var field in metadata.Fields)
        {
            if (!changed.Contains(field.FieldName))
            {
                continue;
            }

            fields[field.FieldName] = ConvertForTransport(field.Property.GetValue(entity));
        }

        return new SharePointListItemDocument(
            metadata.ItemIdProperty?.GetValue(entity)?.ToString(),
            metadata.ETagProperty?.GetValue(entity)?.ToString(),
            TryGetDateTimeOffset(metadata.ModifiedProperty?.GetValue(entity)),
            fields);
    }

    private static object? ConvertSpecialValue(object? value, Type targetType)
    {
        return value is null ? null : ConvertValue(value, targetType);
    }

    private static object? ConvertValue(object? value, Type targetType)
    {
        if (value is null)
        {
            return null;
        }

        var effectiveType = Nullable.GetUnderlyingType(targetType) ?? targetType;

        if (value is JsonElement jsonElement)
        {
            return ConvertJsonElement(jsonElement, effectiveType);
        }

        if (effectiveType == typeof(string))
        {
            return Convert.ToString(value, CultureInfo.InvariantCulture);
        }

        if (effectiveType == typeof(Guid))
        {
            return value is Guid guid ? guid : Guid.Parse(Convert.ToString(value, CultureInfo.InvariantCulture)!);
        }

        if (effectiveType == typeof(DateTimeOffset))
        {
            return value is DateTimeOffset dto
                ? dto
                : DateTimeOffset.Parse(Convert.ToString(value, CultureInfo.InvariantCulture)!, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind);
        }

        if (effectiveType == typeof(DateTime))
        {
            return value is DateTime dt
                ? dt
                : DateTime.Parse(Convert.ToString(value, CultureInfo.InvariantCulture)!, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind);
        }

        if (effectiveType.IsEnum)
        {
            return value is string text
                ? Enum.Parse(effectiveType, text, ignoreCase: true)
                : Enum.ToObject(effectiveType, value);
        }

        if (effectiveType == typeof(string[]))
        {
            return value switch
            {
                string[] texts => texts,
                IEnumerable<string> enumerable => enumerable.ToArray(),
                _ => new[] { Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty },
            };
        }

        if (effectiveType == typeof(bool))
        {
            return value is bool boolean ? boolean : Convert.ToBoolean(value, CultureInfo.InvariantCulture);
        }

        if (effectiveType == typeof(int))
        {
            return value is int integer ? integer : Convert.ToInt32(value, CultureInfo.InvariantCulture);
        }

        if (effectiveType == typeof(long))
        {
            return value is long longValue ? longValue : Convert.ToInt64(value, CultureInfo.InvariantCulture);
        }

        if (effectiveType == typeof(double))
        {
            return value is double doubleValue ? doubleValue : Convert.ToDouble(value, CultureInfo.InvariantCulture);
        }

        if (effectiveType == typeof(decimal))
        {
            return value is decimal decimalValue ? decimalValue : Convert.ToDecimal(value, CultureInfo.InvariantCulture);
        }

        return Convert.ChangeType(value, effectiveType, CultureInfo.InvariantCulture);
    }

    private static object? ConvertJsonElement(JsonElement element, Type targetType)
    {
        if (element.ValueKind == JsonValueKind.Null || element.ValueKind == JsonValueKind.Undefined)
        {
            return null;
        }

        if (targetType == typeof(string))
        {
            return element.ValueKind == JsonValueKind.String ? element.GetString() : element.GetRawText();
        }

        if (targetType == typeof(Guid))
        {
            return element.ValueKind == JsonValueKind.String ? element.GetGuid() : Guid.Parse(element.GetRawText());
        }

        if (targetType == typeof(DateTimeOffset))
        {
            return element.ValueKind == JsonValueKind.String ? element.GetDateTimeOffset() : DateTimeOffset.Parse(element.GetRawText(), CultureInfo.InvariantCulture);
        }

        if (targetType == typeof(DateTime))
        {
            return element.ValueKind == JsonValueKind.String ? element.GetDateTime() : DateTime.Parse(element.GetRawText(), CultureInfo.InvariantCulture);
        }

        if (targetType == typeof(bool))
        {
            return element.GetBoolean();
        }

        if (targetType == typeof(int))
        {
            return element.GetInt32();
        }

        if (targetType == typeof(long))
        {
            return element.GetInt64();
        }

        if (targetType == typeof(double))
        {
            return element.GetDouble();
        }

        if (targetType == typeof(decimal))
        {
            return element.GetDecimal();
        }

        if (targetType == typeof(string[]))
        {
            // Multi-value fields may contain explicit null elements; preserve them
            // so callers can distinguish "no value" from an empty-string value.
            return element.EnumerateArray()
                .Select(item => item.ValueKind == JsonValueKind.Null ? null : item.GetString())
                .ToArray();
        }

        if (targetType.IsEnum)
        {
            var enumValue = element.ValueKind == JsonValueKind.String ? element.GetString() : element.GetRawText();
            return Enum.Parse(targetType, enumValue!, ignoreCase: true);
        }

        return JsonSerializer.Deserialize(element.GetRawText(), targetType);
    }

    private static object? ConvertForTransport(object? value)
    {
        return value switch
        {
            null => null,
            DateTimeOffset dto => dto.ToUniversalTime().ToString("O", CultureInfo.InvariantCulture),
            DateTime dt => dt.ToUniversalTime().ToString("O", CultureInfo.InvariantCulture),
            Guid guid => guid.ToString(),
            Enum enumeration => enumeration.ToString(),
            IEnumerable<string> values when value is not string => values.ToArray(),
            _ => value,
        };
    }

    private static DateTimeOffset? TryGetDateTimeOffset(object? value)
    {
        return value switch
        {
            null => null,
            DateTimeOffset dto => dto,
            DateTime dt => new DateTimeOffset(dt),
            _ => null,
        };
    }
}
