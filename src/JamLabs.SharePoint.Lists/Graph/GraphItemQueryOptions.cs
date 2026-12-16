namespace JamLabs.SharePoint.Lists.Graph;

/// <summary>
/// OData query options for Microsoft Graph list-item reads (ADR-0009).
/// <para>
/// <see cref="Filter"/> and <see cref="OrderBy"/> are passed through <b>verbatim</b> to
/// the Graph query string: the caller owns OData syntax and value escaping (for example
/// single quotes inside filter values). The framework does not parse or validate OData.
/// </para>
/// <para>
/// <see cref="Select"/> names are prefixed with <c>fields/</c> idempotently, so both
/// <c>Title</c> and <c>fields/Title</c> are accepted. <see cref="Top"/> maps to
/// <c>$top</c>, which Graph applies per page; <c>@odata.nextLink</c> pagination is
/// still followed to completion.
/// </para>
/// </summary>
/// <param name="Top">Maximum number of items per page (<c>$top</c>).</param>
/// <param name="Select">Field names to project (<c>$select</c>); <c>fields/</c> prefix applied when missing.</param>
/// <param name="OrderBy">Raw <c>$orderby</c> clause, passed through verbatim.</param>
/// <param name="Filter">Raw <c>$filter</c> clause, passed through verbatim.</param>
public sealed record GraphItemQueryOptions(
    int? Top = null,
    IReadOnlyList<string>? Select = null,
    string? OrderBy = null,
    string? Filter = null);