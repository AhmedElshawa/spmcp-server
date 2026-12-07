namespace SPMCP.Indexer.ChangeTracking;

/// <summary>
/// Result of one GetListItemChangesSinceToken call (after following any pagination within that
/// logical query). <paramref name="TokenInvalid"/> is set when SharePoint reported the supplied
/// change token as invalid/expired via a Changes/Id ChangeType="InvalidToken" marker; callers must
/// treat that as the only trigger for falling back to a full crawl (see
/// SpChangeTrackingFailureKind for the separate, transient, HTTP-level failure classification).
/// </summary>
public sealed record ChangeQueryResult(
    string? LastChangeToken,
    IReadOnlyList<SpChangeRow> Rows,
    bool TokenInvalid,
    string? ListItemCollectionPositionNext);
