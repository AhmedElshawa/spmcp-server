namespace SPMCP.Indexer.ChangeTracking;

/// <summary>
/// Why a GetListItemChangesSinceToken call could not be completed. Only <see cref="InvalidToken"/>
/// (a confirmed expired/invalid change token) may trigger a full-crawl reconciliation; every other
/// kind must be treated as transient so the existing checkpoint is preserved and the cycle is
/// retried unchanged next time (Section 9: "Do not treat every SharePoint error as an expired
/// token").
/// </summary>
public enum SpChangeTrackingFailureKind
{
    InvalidToken,
    Authentication,
    Authorization,
    Timeout,
    Throttled,
    ServerError,
    MalformedResponse,
    Unknown
}

public sealed class SharePointChangeTrackingException : Exception
{
    public SpChangeTrackingFailureKind FailureKind { get; }

    public SharePointChangeTrackingException(SpChangeTrackingFailureKind failureKind, string message, Exception? inner = null)
        : base(message, inner)
    {
        FailureKind = failureKind;
    }

    /// <summary>
    /// True for failure kinds that should never advance/invalidate the checkpoint -- the caller
    /// should log and retry on the next cycle instead of reconciling or deleting anything.
    /// </summary>
    public bool IsTransient =>
        FailureKind is SpChangeTrackingFailureKind.Timeout
            or SpChangeTrackingFailureKind.Throttled
            or SpChangeTrackingFailureKind.ServerError
            or SpChangeTrackingFailureKind.Unknown;
}
