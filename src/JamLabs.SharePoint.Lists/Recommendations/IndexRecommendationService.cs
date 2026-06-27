using JamLabs.SharePoint.Lists.Metadata;

namespace JamLabs.SharePoint.Lists.Recommendations;

public sealed record SharePointQueryObservation(string FieldName, bool UsedForFilter = false, bool UsedForSort = false, int Occurrences = 1);

public sealed record SharePointIndexRecommendation(string FieldName, int Score, string Reason);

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
                string.Join("; ", reasons.Distinct(StringComparer.OrdinalIgnoreCase))));
        }

        return recommendations
            .OrderByDescending(recommendation => recommendation.Score)
            .ThenBy(recommendation => recommendation.FieldName, StringComparer.OrdinalIgnoreCase)
            .ToArray();
    }
}
