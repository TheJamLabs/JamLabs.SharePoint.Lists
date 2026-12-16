namespace JamLabs.SharePoint.Lists.Policies;

/// <summary>
/// One filter comparison against a list column (Helpdesk §c2/§5 parity, gap 5). <see cref="Value"/>
/// is the stored form of the value (a choice as its string name, a date as ISO-8601) — never a raw
/// enum — so the clause stays list-agnostic until the consumer maps it.
/// </summary>
/// <param name="Column">The column name the clause names.</param>
/// <param name="Op">The comparison.</param>
/// <param name="Value">The stored-form value; null for missingness checks.</param>
public sealed record QueryFilterClause(string Column, QueryFilterOp Op, string? Value);

/// <summary>The comparisons a query gate understands.</summary>
public enum QueryFilterOp
{
    Equal,
    NotEqual,
    In,
    LessThan,
    LessThanOrEqual,
    GreaterThan,
    GreaterThanOrEqual,
    Contains,
}

/// <summary>
/// The §5 pre-request gates a consumer can run before any HTTP traffic leaves (Helpdesk §c2 gap 5):
/// field-belongs (B-03/N-04), choice-valued filters (B-02), and the growing-list boundedness rule
/// (N-05). The framework ships <see cref="StandardQueryGates"/>; a consumer may supply its own
/// implementation (with its own exception types) through the same interface.
/// </summary>
public interface IQueryGate
{
    /// <summary>
    /// Asserts every filter/sort column names a column of the list (field-belongs, B-03/N-04).
    /// Throws when a column does not exist on the list.
    /// </summary>
    void CheckFieldBelongs(string listName, IReadOnlyCollection<string> columnNames, IEnumerable<QueryFilterClause> filterClauses, IEnumerable<string> sortColumns);

    /// <summary>
    /// Asserts a choice-valued filter names stored choice names only (B-02). <paramref name="choiceColumns"/>
    /// maps a column name to its stored choice names; a clause on a column absent from the map is not
    /// choice-valued and passes. Throws when a named value is not a stored choice name.
    /// </summary>
    void CheckChoiceValues(string listName, IReadOnlyDictionary<string, IReadOnlyList<string>> choiceColumns, IEnumerable<QueryFilterClause> filterClauses);

    /// <summary>
    /// Asserts a growing-list read is bounded (N-05): an <paramref name="archiveBucketColumn"/>
    /// predicate, or a range/point predicate on an indexed timestamp column. Throws when the read
    /// would be an unbounded sweep.
    /// </summary>
    void CheckBounded(string listName, bool growing, string? archiveBucketColumn, IReadOnlyCollection<string> indexedTimestampColumns, IEnumerable<QueryFilterClause> filterClauses);
}

/// <summary>
/// The framework's standard §5 gates. Every gate throws <see cref="QueryGateViolationException"/>
/// (a consumer may catch it and re-throw its own typed exception — Helpdesk maps it to
/// UnknownFieldException/ScanThresholdException at its edge).
/// </summary>
public sealed class StandardQueryGates : IQueryGate
{
    public void CheckFieldBelongs(
        string listName,
        IReadOnlyCollection<string> columnNames,
        IEnumerable<QueryFilterClause> filterClauses,
        IEnumerable<string> sortColumns)
    {
        ArgumentNullException.ThrowIfNull(columnNames);

        foreach (var clause in filterClauses)
        {
            if (!columnNames.Contains(clause.Column))
            {
                throw new QueryGateViolationException(
                    $"Filter on query for '{listName}' names column '{clause.Column}', which does not exist on that list (B-03, N-04).");
            }
        }

        foreach (var column in sortColumns)
        {
            if (!columnNames.Contains(column))
            {
                throw new QueryGateViolationException(
                    $"Sort on query for '{listName}' names column '{column}', which does not exist on that list (B-03, N-04).");
            }
        }
    }

    public void CheckChoiceValues(
        string listName,
        IReadOnlyDictionary<string, IReadOnlyList<string>> choiceColumns,
        IEnumerable<QueryFilterClause> filterClauses)
    {
        ArgumentNullException.ThrowIfNull(choiceColumns);

        foreach (var clause in filterClauses)
        {
            if (!choiceColumns.TryGetValue(clause.Column, out var storedNames))
            {
                continue;
            }

            if (clause.Value is null)
            {
                continue; // missingness, not a choice name
            }

            string[] names = clause.Op == QueryFilterOp.In
                ? clause.Value.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
                : [clause.Value];

            foreach (var name in names)
            {
                if (!storedNames.Contains(name))
                {
                    throw new QueryGateViolationException(
                        $"Choice filter on '{clause.Column}' of '{listName}' names '{name}', which is not one of the stored choice names: {string.Join(", ", storedNames)} (B-02, Section 5 (9)).");
                }
            }
        }
    }

    public void CheckBounded(
        string listName,
        bool growing,
        string? archiveBucketColumn,
        IReadOnlyCollection<string> indexedTimestampColumns,
        IEnumerable<QueryFilterClause> filterClauses)
    {
        if (!growing)
        {
            return;
        }

        var clauses = filterClauses.ToArray();

        var hasBucket = archiveBucketColumn is not null
            && clauses.Any(c => c.Op is QueryFilterOp.Equal or QueryFilterOp.In && c.Column == archiveBucketColumn);
        if (hasBucket)
        {
            return;
        }

        var bounded = indexedTimestampColumns.ToHashSet(StringComparer.Ordinal);
        var hasRange = clauses.Any(c =>
            bounded.Contains(c.Column)
            && c.Op is QueryFilterOp.LessThan or QueryFilterOp.LessThanOrEqual
                or QueryFilterOp.GreaterThan or QueryFilterOp.GreaterThanOrEqual);
        var hasPointRead = clauses.Any(c =>
            bounded.Contains(c.Column)
            && c.Op == QueryFilterOp.Equal
            && c.Value is not null);

        if (!hasRange && !hasPointRead)
        {
            throw new QueryGateViolationException(
                $"Read of growing list '{listName}' carries no ArchiveBucket predicate and no range on an indexed timestamp ({string.Join(", ", indexedTimestampColumns)}); the N-05 rule refuses an unbounded sweep.");
        }
    }
}

/// <summary>
/// A §5 pre-request gate refused the query. Derives from <see cref="InvalidOperationException"/> so
/// consumers that already catch that type keep working; Helpdesk maps it to its own typed exceptions
/// (UnknownFieldException / ScanThresholdException) at its edge.
/// </summary>
public class QueryGateViolationException : InvalidOperationException
{
    public QueryGateViolationException(string message) : base(message)
    {
    }
}
