namespace JamLabs.SharePoint.Lists.Graph;

/// <summary>
/// OData query options for Microsoft Graph list-item reads (ADR-0009).
/// <para>
/// <see cref="Filter"/> and <see cref="OrderBy"/> are passed through <b>verbatim</b> to
/// the Graph query string: the caller owns OData syntax and value escaping (for example
/// single quotes inside filter values). The framework does not parse or validate OData.
/// This is the documented contract (Helpdesk §c2 gap 7): consumers that build clauses
/// (Helpdesk's <c>GraphTicketStore</c>) escape values themselves; the framework never
/// re-escapes, so a caller-escaped clause arrives at Graph exactly as written.
/// </para>
/// <para>
/// <see cref="Select"/> names are prefixed with <c>fields/</c> idempotently, so both
/// <c>Title</c> and <c>fields/Title</c> are accepted. <see cref="Top"/> maps to
/// <c>$top</c>, clamped to 1..<see cref="MaxTop"/> (200) — Graph's own page ceiling; a
/// <c>Top</c> outside that range is clamped, never sent raw.
/// </para>
/// <para>
/// Pagination is <b>not</b> followed to completion when <see cref="FollowAllPages"/> is
/// false: the first page's <c>@odata.nextLink</c> is returned verbatim as a resumable
/// cursor (<see cref="GraphListPage.NextContinuationToken"/>), and the caller resumes by
/// passing it as <see cref="ContinuationToken"/>. When <see cref="FollowAllPages"/> is
/// true (the default), pages are followed until the nextLink is absent.
/// </para>
/// </summary>
/// <param name="Top">Maximum number of items per page (<c>$top</c>); clamped to 1..<see cref="MaxTop"/>.</param>
/// <param name="Select">Field names to project (<c>$select</c>); <c>fields/</c> prefix applied when missing.</param>
/// <param name="OrderBy">Raw <c>$orderby</c> clause, passed through verbatim.</param>
/// <param name="Filter">Raw <c>$filter</c> clause, passed through verbatim.</param>
/// <param name="ContinuationToken">A previous page's <c>@odata.nextLink</c>, honoured verbatim as the first request (a resume).</param>
/// <param name="FollowAllPages">When true (default), follow <c>@odata.nextLink</c> to completion; when false, return one page plus the cursor.</param>
public sealed record GraphItemQueryOptions(
    int? Top = null,
    IReadOnlyList<string>? Select = null,
    string? OrderBy = null,
    string? Filter = null,
    string? ContinuationToken = null,
    bool FollowAllPages = true,
    string? Expand = null,
    bool ExpandFields = true,
    bool SendPreferPaginate = true,
    bool FollowCursor = false)
{
    /// <summary>The framework's <c>$top</c> ceiling (Helpdesk §c2 parity: 1..200).</summary>
    public const int MaxTop = 200;

    /// <summary>The framework's <c>$top</c> floor.</summary>
    public const int MinTop = 1;

    /// <summary>
    /// Builds the options for a byte-faithful §c2 read (Helpdesk parity): no <c>$expand=fields</c>
    /// (the consumer selects the flat columns itself), the caller's <c>$expand</c> when given, and
    /// the <c>Prefer: paginate</c> header on reads.
    /// </summary>
    public static GraphItemQueryOptions ForWireContract(
        int? top,
        IReadOnlyList<string>? select,
        string? orderBy,
        string? filter,
        string? continuationToken = null,
        bool followAllPages = true,
        string? expand = null)
        => new(
            Top: top,
            Select: select,
            OrderBy: orderBy,
            Filter: filter,
            ContinuationToken: continuationToken,
            FollowAllPages: followAllPages,
            Expand: expand,
            ExpandFields: false,
            SendPreferPaginate: true);
}

/// <summary>
/// One list read as the client returns it: the rows of the page(s) read, and — when
/// <see cref="GraphItemQueryOptions.FollowAllPages"/> is false — the <c>@odata.nextLink</c>
/// verbatim as a resumable cursor (null when the page was the last one).
/// </summary>
public sealed record GraphListPage(IReadOnlyList<SharePointListItemDocument> Items, string? NextContinuationToken);
