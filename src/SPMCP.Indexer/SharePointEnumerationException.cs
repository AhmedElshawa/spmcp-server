namespace SPMCP.Indexer;

/// <summary>
/// Raised when GetAllDocumentsAsync receives a response it cannot safely interpret: a missing
/// root/results shape, a non-folder row with no expanded File object, or a File object missing
/// Name/ServerRelativeUrl. Document parsing errors must not be swallowed (they previously were,
/// which silently produced "Found 0 files" crawls) -- throwing here lets the existing
/// RunFullCrawlCycleAsync/RunIncrementalCycleAsync catch blocks mark the cycle failed, which in
/// turn blocks both stale-point pruning and checkpoint advancement for this cycle.
/// </summary>
public sealed class SharePointEnumerationException : Exception
{
    public SharePointEnumerationException(string message) : base(message) { }
}
