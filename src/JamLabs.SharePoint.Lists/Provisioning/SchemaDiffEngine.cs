using JamLabs.SharePoint.Lists.Provisioning;

namespace JamLabs.SharePoint.Lists.Provisioning;

public sealed class SchemaDiffEngine : ISchemaDiffEngine
{
    public SchemaReconciliationPlan BuildPlan(ListSchemaDefinition declaredSchema, ExistingListSchema? currentSchema)
    {
        ArgumentNullException.ThrowIfNull(declaredSchema);

        var operations = new List<SchemaReconciliationOperation>();
        if (currentSchema is null)
        {
            operations.Add(new SchemaReconciliationOperation(
                declaredSchema.ListName,
                null,
                SchemaReconciliationOperationType.CreateList,
                IsBreaking: false,
                IsAllowedInApplyNonBreaking: true,
                new Dictionary<string, string?>
                {
                    ["reason"] = "List is missing.",
                }));

            foreach (var column in declaredSchema.Columns)
            {
                operations.Add(new SchemaReconciliationOperation(
                    declaredSchema.ListName,
                    column.InternalName,
                    SchemaReconciliationOperationType.CreateColumn,
                    IsBreaking: false,
                    IsAllowedInApplyNonBreaking: true,
                    new Dictionary<string, string?>
                    {
                        ["columnType"] = column.ColumnType.ToString(),
                        ["required"] = column.Required.ToString(),
                        ["defaultValue"] = column.DefaultValue,
                        ["isIndexed"] = column.IsIndexed.ToString(),
                        ["isUnique"] = column.IsUnique.ToString(),
                        ["allowMultipleSelection"] = column.AllowMultipleSelection?.ToString(),
                        ["lookupListId"] = column.LookupListId,
                        ["lookupFieldInternalName"] = column.LookupFieldInternalName,
                        ["indexPolicy"] = column.IndexPolicy,
                        ["contentTypeId"] = column.ContentTypeId,
                        ["choices"] = column.Choices is null ? null : string.Join("|", column.Choices),
                    }));
            }

            return new SchemaReconciliationPlan(declaredSchema, operations, DateTimeOffset.UtcNow);
        }

        var currentColumns = currentSchema.Columns.ToDictionary(
            column => column.InternalName,
            StringComparer.OrdinalIgnoreCase);

        foreach (var declaredColumn in declaredSchema.Columns)
        {
            if (!currentColumns.TryGetValue(declaredColumn.InternalName, out var currentColumn))
            {
                operations.Add(new SchemaReconciliationOperation(
                    declaredSchema.ListName,
                    declaredColumn.InternalName,
                    SchemaReconciliationOperationType.CreateColumn,
                    IsBreaking: false,
                    IsAllowedInApplyNonBreaking: true,
                    new Dictionary<string, string?>
                    {
                        ["columnType"] = declaredColumn.ColumnType.ToString(),
                        ["required"] = declaredColumn.Required.ToString(),
                        ["defaultValue"] = declaredColumn.DefaultValue,
                        ["isIndexed"] = declaredColumn.IsIndexed.ToString(),
                        ["isUnique"] = declaredColumn.IsUnique.ToString(),
                        ["allowMultipleSelection"] = declaredColumn.AllowMultipleSelection?.ToString(),
                        ["lookupListId"] = declaredColumn.LookupListId,
                        ["lookupFieldInternalName"] = declaredColumn.LookupFieldInternalName,
                        ["indexPolicy"] = declaredColumn.IndexPolicy,
                        ["contentTypeId"] = declaredColumn.ContentTypeId,
                        ["choices"] = declaredColumn.Choices is null ? null : string.Join("|", declaredColumn.Choices),
                    }));
                continue;
            }

            var details = new Dictionary<string, string?>(StringComparer.OrdinalIgnoreCase);
            var isBreaking = false;
            var needsUpdate = false;

            if (declaredColumn.ColumnType != currentColumn.ColumnType)
            {
                needsUpdate = true;
                isBreaking = true;
                details["columnType.from"] = currentColumn.ColumnType.ToString();
                details["columnType.to"] = declaredColumn.ColumnType.ToString();
            }

            if (declaredColumn.Required != currentColumn.Required)
            {
                needsUpdate = true;
                if (!currentColumn.Required && declaredColumn.Required)
                {
                    isBreaking = true;
                }

                details["required.from"] = currentColumn.Required.ToString();
                details["required.to"] = declaredColumn.Required.ToString();
            }

            var declaredDefault = declaredColumn.DefaultValue ?? string.Empty;
            var currentDefault = currentColumn.DefaultValue ?? string.Empty;
            if (!string.Equals(declaredDefault, currentDefault, StringComparison.Ordinal))
            {
                needsUpdate = true;
                details["defaultValue.from"] = currentColumn.DefaultValue;
                details["defaultValue.to"] = declaredColumn.DefaultValue;
            }

            if (declaredColumn.IsIndexed != currentColumn.IsIndexed)
            {
                needsUpdate = true;
                if (currentColumn.IsIndexed && !declaredColumn.IsIndexed)
                {
                    isBreaking = true;
                }

                details["isIndexed.from"] = currentColumn.IsIndexed.ToString();
                details["isIndexed.to"] = declaredColumn.IsIndexed.ToString();
            }

            if (declaredColumn.IsUnique != currentColumn.IsUnique)
            {
                needsUpdate = true;
                if (!currentColumn.IsUnique && declaredColumn.IsUnique)
                {
                    isBreaking = true;
                }

                details["isUnique.from"] = currentColumn.IsUnique.ToString();
                details["isUnique.to"] = declaredColumn.IsUnique.ToString();
            }

            var declaredMultiple = declaredColumn.AllowMultipleSelection;
            var currentMultiple = currentColumn.AllowMultipleSelection;
            if (declaredMultiple.HasValue && declaredMultiple != currentMultiple)
            {
                needsUpdate = true;
                details["allowMultipleSelection.from"] = currentMultiple?.ToString();
                details["allowMultipleSelection.to"] = declaredMultiple.Value.ToString();
            }

            var declaredLookupList = declaredColumn.LookupListId ?? string.Empty;
            var currentLookupList = currentColumn.LookupListId ?? string.Empty;
            if (!string.Equals(declaredLookupList, currentLookupList, StringComparison.OrdinalIgnoreCase))
            {
                needsUpdate = true;
                isBreaking = true;
                details["lookupListId.from"] = currentColumn.LookupListId;
                details["lookupListId.to"] = declaredColumn.LookupListId;
            }

            var declaredLookupField = declaredColumn.LookupFieldInternalName ?? string.Empty;
            var currentLookupField = currentColumn.LookupFieldInternalName ?? string.Empty;
            if (!string.Equals(declaredLookupField, currentLookupField, StringComparison.OrdinalIgnoreCase))
            {
                needsUpdate = true;
                isBreaking = true;
                details["lookupFieldInternalName.from"] = currentColumn.LookupFieldInternalName;
                details["lookupFieldInternalName.to"] = declaredColumn.LookupFieldInternalName;
            }

            if (!needsUpdate)
            {
                operations.Add(new SchemaReconciliationOperation(
                    declaredSchema.ListName,
                    declaredColumn.InternalName,
                    SchemaReconciliationOperationType.NoOp,
                    IsBreaking: false,
                    IsAllowedInApplyNonBreaking: true,
                    new Dictionary<string, string?>
                    {
                        ["reason"] = "Schema already compliant.",
                    }));
                continue;
            }

            operations.Add(new SchemaReconciliationOperation(
                declaredSchema.ListName,
                declaredColumn.InternalName,
                isBreaking
                    ? SchemaReconciliationOperationType.Conflict
                    : SchemaReconciliationOperationType.UpdateColumn,
                IsBreaking: isBreaking,
                IsAllowedInApplyNonBreaking: !isBreaking,
                details));
        }

        return new SchemaReconciliationPlan(declaredSchema, operations, DateTimeOffset.UtcNow);
    }
}
