namespace SPMCP.Indexer.ChangeTracking;

/// <summary>
/// One parsed change-log entry. <paramref name="HasRowData"/> distinguishes a row whose current
/// field values were returned (Add/Update, or a changed item whose row happened to still be
/// included) from a bare Changes/Id event with no row at all -- confirmed live to be exactly how
/// a deletion is reported (an &lt;Id ChangeType="Delete"&gt; element with no matching rowset row).
/// </summary>
public sealed record SpChangeRow(
    int ItemId,
    string? UniqueId,
    SpChangeType ChangeType,
    string? FileLeafRef,
    string? FileRef,
    bool IsFolder,
    bool HasRowData);
