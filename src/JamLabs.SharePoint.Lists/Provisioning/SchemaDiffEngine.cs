using JamLabs.SharePoint.Lists.Provisioning;

namespace JamLabs.SharePoint.Lists.Provisioning;

public sealed class SchemaDiffEngine : ISchemaDiffEngine
{
    // ASCII unit separator: choice values may contain '|', so the split-safe delimiter wins.
    private const char ChoiceSeparator = '\u001F';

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
                        ["choices"] = column.Choices is null ? null : string.Join(ChoiceSeparator, column.Choices),
                    }));
            }

            return new SchemaReconciliationPlan(declaredSchema, operations, DateTimeOffset.UtcNow);
        }

        // Case-insensitive dedupe by internal name; on a malformed duplicate the first column wins
        // instead of throwing and aborting the whole plan.
        var currentColumns = currentSchema.Columns
            .GroupBy(column => column.InternalName, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.First(), StringComparer.OrdinalIgnoreCase);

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
                        ["choices"] = declaredColumn.Choices is null ? null : string.Join(ChoiceSeparator, declaredColumn.Choices),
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

            var declaredContentTypeId = declaredColumn.ContentTypeId ?? string.Empty;
            var currentContentTypeId = currentColumn.ContentTypeId ?? string.Empty;
            if (!string.Equals(declaredContentTypeId, currentContentTypeId, StringComparison.OrdinalIgnoreCase))
            {
                needsUpdate = true;
                isBreaking = true;
                details["contentTypeId.from"] = currentColumn.ContentTypeId;
                details["contentTypeId.to"] = declaredColumn.ContentTypeId;
            }

            var declaredIndexPolicy = declaredColumn.IndexPolicy ?? string.Empty;
            var currentIndexPolicy = currentColumn.IndexPolicy ?? string.Empty;
            if (!string.Equals(declaredIndexPolicy, currentIndexPolicy, StringComparison.OrdinalIgnoreCase))
            {
                needsUpdate = true;
                details["indexPolicy.from"] = currentColumn.IndexPolicy;
                details["indexPolicy.to"] = declaredColumn.IndexPolicy;
            }

            // Choice drift (ADR-0009): compared only when both sides declare choices;
            // null on either side means "not declared/unknown" and is not compared.
            // Drift is non-breaking: Graph PATCH of choice.choices keeps existing item values.
            if (declaredColumn.ColumnType == SharePointColumnType.Choice &&
                currentColumn.ColumnType == SharePointColumnType.Choice &&
                declaredColumn.Choices is not null &&
                currentColumn.Choices is not null)
            {
                var declaredChoices = declaredColumn.Choices;
                var currentChoices = currentColumn.Choices;
                if (!declaredChoices.SequenceEqual(currentChoices, StringComparer.Ordinal))
                {
                    needsUpdate = true;
                    details["choices.from"] = string.Join(ChoiceSeparator, currentChoices);
                    details["choices.to"] = string.Join(ChoiceSeparator, declaredChoices);
                    var currentSet = currentChoices.ToHashSet(StringComparer.Ordinal);
                    var declaredSet = declaredChoices.ToHashSet(StringComparer.Ordinal);
                    var added = declaredChoices.Where(choice => !currentSet.Contains(choice)).ToArray();
                    var removed = currentChoices.Where(choice => !declaredSet.Contains(choice)).ToArray();
                    details["choices.added"] = added.Length == 0 ? null : string.Join(ChoiceSeparator, added);
                    details["choices.removed"] = removed.Length == 0 ? null : string.Join(ChoiceSeparator, removed);
                }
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

            // The executor needs the target type to place type-specific properties (e.g. lookup
            // allowMultipleValues vs personOrGroup allowMultipleSelection) in the update payload.
            details["columnType"] = declaredColumn.ColumnType.ToString();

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

        var declaredInternalNames = declaredSchema.Columns
            .GroupBy(column => column.InternalName, StringComparer.OrdinalIgnoreCase)
            .Select(group => group.Key)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        foreach (var currentColumn in currentSchema.Columns)
        {
            if (declaredInternalNames.Contains(currentColumn.InternalName))
            {
                continue;
            }

            operations.Add(new SchemaReconciliationOperation(
                declaredSchema.ListName,
                currentColumn.InternalName,
                SchemaReconciliationOperationType.DeleteColumn,
                IsBreaking: true,
                IsAllowedInApplyNonBreaking: false,
                new Dictionary<string, string?>
                {
                    ["columnType"] = currentColumn.ColumnType.ToString(),
                    ["isIndexed"] = currentColumn.IsIndexed.ToString(),
                    ["reason"] = "Column exists in the list but is not part of the declared schema; it would be deleted.",
                }));
        }

        return new SchemaReconciliationPlan(declaredSchema, operations, DateTimeOffset.UtcNow);
    }
}
