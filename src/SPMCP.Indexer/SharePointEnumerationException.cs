namespace SPMCP.Indexer;

/// <summary>
/// Raised when GetAllDocumentsAsync receives a response whose overall shape it cannot safely
/// interpret (a missing root 'd'/results structure). Individual unparseable rows (a non-folder
/// row with no expanded File object, a File object missing Name/ServerRelativeUrl, a numeric vs.
/// string ValueKind mismatch) are no longer thrown as this exception -- they are recorded as
/// SharePointService.DocumentParseFailure entries and skipped so one bad row does not hide the
/// rest of the page. GetAllDocumentsAsync still surfaces a non-zero parse-failure count to
/// RunFullCrawlCycleAsync, which fails the cycle closed (no checkpoint advance, no stale-point
/// pruning) exactly as it already does when this exception is thrown.
/// </summary>
public sealed class SharePointEnumerationException : Exception
{
    public SharePointEnumerationException(string message) : base(message) { }
}
