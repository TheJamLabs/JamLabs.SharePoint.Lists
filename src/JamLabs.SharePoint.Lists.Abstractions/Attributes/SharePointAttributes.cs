namespace JamLabs.SharePoint.Lists.Attributes;

[AttributeUsage(AttributeTargets.Class, AllowMultiple = false, Inherited = false)]
public sealed class SharePointListAttribute : Attribute
{
    public SharePointListAttribute(string listName)
    {
        if (string.IsNullOrWhiteSpace(listName))
        {
            throw new ArgumentException("List name is required.", nameof(listName));
        }

        ListName = listName;
    }

    public string ListName { get; }
}

[AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
public sealed class SharePointFieldAttribute : Attribute
{
    public SharePointFieldAttribute(string fieldName)
    {
        if (string.IsNullOrWhiteSpace(fieldName))
        {
            throw new ArgumentException("Field name is required.", nameof(fieldName));
        }

        FieldName = fieldName;
    }

    public string FieldName { get; }

    public bool IsKey { get; init; }

    public bool IsIndexed { get; init; }

    public bool IsFilterable { get; init; }

    public bool IsSortable { get; init; }
}

[AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
public sealed class SharePointItemIdAttribute : Attribute;

[AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
public sealed class SharePointETagAttribute : Attribute;

[AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
public sealed class SharePointModifiedAttribute : Attribute;
