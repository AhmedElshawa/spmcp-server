namespace SPMCP.Indexer.ChangeTracking;

/// <summary>
/// Durable incremental-crawl state. Contains no credentials and no document content -- only
/// identity/bookkeeping needed to resume crawling from the last successfully processed change.
/// </summary>
public sealed class IndexerCheckpoint
{
    public int Version { get; set; } = 1;
    public string ListId { get; set; } = "";
    public string ListTitle { get; set; } = "";
    public string? ChangeToken { get; set; }
    public DateTime? LastSuccessfulCycleUtc { get; set; }

    /// <summary>
    /// ItemId -&gt; last known server-relative URL. Needed to resolve deletions (which arrive as a
    /// bare item ID with no row data) and to detect renames/moves (an Add/Update row whose item ID
    /// is already known under a different URL).
    /// </summary>
    public Dictionary<int, string> ItemUrls { get; set; } = new();
}
