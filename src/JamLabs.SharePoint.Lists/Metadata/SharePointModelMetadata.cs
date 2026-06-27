using System.Reflection;

namespace JamLabs.SharePoint.Lists.Metadata;

public sealed record SharePointFieldMetadata(
    PropertyInfo Property,
    string FieldName,
    bool IsKey,
    bool IsIndexed,
    bool IsFilterable,
    bool IsSortable);

public sealed record SharePointModelMetadata(
    Type ModelType,
    string ListName,
    IReadOnlyList<SharePointFieldMetadata> Fields,
    IReadOnlyList<SharePointFieldMetadata> KeyFields,
    PropertyInfo? ItemIdProperty,
    PropertyInfo? ETagProperty,
    PropertyInfo? ModifiedProperty);
