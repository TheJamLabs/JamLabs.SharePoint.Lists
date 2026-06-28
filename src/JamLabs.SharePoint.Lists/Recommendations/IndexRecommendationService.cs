using JamLabs.SharePoint.Lists.Metadata;

namespace JamLabs.SharePoint.Lists.Recommendations;

public sealed record SharePointQueryObservation(string FieldName, bool UsedForFilter = false, bool UsedForSort = false, int Occurrences = 1);

public enum RecommendationSeverity
{
    Low,
    Medium,
    High,
}

public enum IndexDriftKind
{
    MissingIndex,
    StaleIndex,
    NonCompliantQueryPattern,
}

public sealed record SharePointIndexRecommendation(
    string FieldName,
    int Score,
    RecommendationSeverity Severity,
    string Reason,
    string Remediation);

public sealed record IndexDriftFinding(
    string FieldName,
    IndexDriftKind Kind,
    RecommendationSeverity Severity,
    string Message,
    string Remediation);

public sealed class IndexRecommendationService
{
    private readonly SharePointModelMetadataProvider _metadataProvider;

    public IndexRecommendationService(SharePointModelMetadataProvider metadataProvider)
    {
        _metadataProvider = metadataProvider;
    }

    public IReadOnlyList<SharePointIndexRecommendation> RecommendFor<T>(IEnumerable<SharePointQueryObservation> observations)
    {
        ArgumentNullException.ThrowIfNull(observations);

        var metadata = _metadataProvider.GetMetadata<T>();
        var mappedFields = metadata.Fields.ToDictionary(field => field.FieldName, StringComparer.OrdinalIgnoreCase);
        var recommendations = new List<SharePointIndexRecommendation>();

        foreach (var group in observations.GroupBy(observation => observation.FieldName, StringComparer.OrdinalIgnoreCase))
        {
            if (!mappedFields.TryGetValue(group.Key, out var field) || field.IsIndexed)
            {
                continue;
            }

            var totalUses = group.Sum(item => Math.Max(item.Occurrences, 1));
            var usedForFilter = group.Any(item => item.UsedForFilter);
            var usedForSort = group.Any(item => item.UsedForSort);

            if (!usedForFilter && !usedForSort)
            {
                continue;
            }

            var score = totalUses;
            if (usedForFilter)
            {
                score += 3;
            }

            if (usedForSort)
            {
                score += 2;
            }

            var reasons = new List<string>();
            if (usedForFilter)
            {
                reasons.Add("frequently filtered");
            }

            if (usedForSort)
            {
                reasons.Add("frequently sorted");
            }

            if (field.IsFilterable)
            {
                reasons.Add("model marks the field as filterable");
            }

            if (field.IsSortable)
            {
                reasons.Add("model marks the field as sortable");
            }

            recommendations.Add(new SharePointIndexRecommendation(
                field.FieldName,
                score,
                score >= 10 ? RecommendationSeverity.High : RecommendationSeverity.Medium,
                string.Join("; ", reasons.Distinct(StringComparer.OrdinalIgnoreCase)),
                $"Mark '{field.FieldName}' as indexed in list schema provisioning."));
        }

        return recommendations
            .OrderByDescending(recommendation => recommendation.Score)
            .ThenBy(recommendation => recommendation.FieldName, StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }

    public IReadOnlyList<IndexDriftFinding> AnalyzeDriftFor<T>(
        Provisioning.ExistingListSchema? currentSchema,
        IEnumerable<SharePointQueryObservation> observations)
    {
        ArgumentNullException.ThrowIfNull(observations);

        var metadata = _metadataProvider.GetMetadata<T>();
        var metadataFields = metadata.Fields.ToDictionary(field => field.FieldName, StringComparer.OrdinalIgnoreCase);
        var indexedSchemaFields = currentSchema is null
            ? new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            : currentSchema.Columns
                .Where(column => column.IsIndexed)
                .Select(column => column.InternalName)
                .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var findings = new List<IndexDriftFinding>();

        foreach (var field in metadata.Fields.Where(field => field.IsIndexed))
        {
            if (!indexedSchemaFields.Contains(field.FieldName))
            {
                findings.Add(new IndexDriftFinding(
                    field.FieldName,
                    IndexDriftKind.MissingIndex,
                    RecommendationSeverity.High,
                    $"Field '{field.FieldName}' is marked indexed in model metadata but not indexed in the current list schema.",
                    $"Create or update an index for '{field.FieldName}' via provisioning."));
            }
        }

        foreach (var indexedField in indexedSchemaFields)
        {
            if (metadataFields.TryGetValue(indexedField, out var metadataField) && metadataField.IsIndexed)
            {
                continue;
            }

            var observedUsage = observations.Any(observation =>
                string.Equals(observation.FieldName, indexedField, StringComparison.OrdinalIgnoreCase) &&
                (observation.UsedForFilter || observation.UsedForSort));
            if (!observedUsage)
            {
                findings.Add(new IndexDriftFinding(
                    indexedField,
                    IndexDriftKind.StaleIndex,
                    RecommendationSeverity.Medium,
                    $"Field '{indexedField}' is indexed but not declared indexed in model metadata and has no observed query pressure.",
                    $"Review whether index '{indexedField}' can be removed or move declaration into model metadata."));
            }
        }

        foreach (var group in observations.GroupBy(observation => observation.FieldName, StringComparer.OrdinalIgnoreCase))
        {
            if (!metadataFields.TryGetValue(group.Key, out var metadataField))
            {
                continue;
            }

            var queryDriven = group.Any(item => item.UsedForFilter || item.UsedForSort);
            if (!queryDriven)
            {
                continue;
            }

            var schemaIndexed = indexedSchemaFields.Contains(group.Key);
            if (!schemaIndexed)
            {
                var severity = group.Sum(item => Math.Max(item.Occurrences, 1)) >= 5
                    ? RecommendationSeverity.High
                    : RecommendationSeverity.Medium;
                findings.Add(new IndexDriftFinding(
                    group.Key,
                    IndexDriftKind.NonCompliantQueryPattern,
                    severity,
                    $"Field '{group.Key}' is used in filter/sort patterns without an active index.",
                    $"Add an index for '{group.Key}' and set IsIndexed on the model field."));
            }
            else if (!metadataField.IsIndexed)
            {
                findings.Add(new IndexDriftFinding(
                    group.Key,
                    IndexDriftKind.NonCompliantQueryPattern,
                    RecommendationSeverity.Low,
                    $"Field '{group.Key}' is indexed in schema but not marked IsIndexed in model metadata.",
                    $"Set IsIndexed on the model field to keep metadata and schema aligned."));
            }
        }

        return findings
            .OrderByDescending(finding => finding.Severity)
            .ThenBy(finding => finding.FieldName, StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }
}
