namespace SPMCP.Indexer.ChangeTracking;

/// <summary>
/// Normalized classification for a SharePoint change-log row or Changes/Id event, independent of
/// the exact SP.ChangeType string SharePoint returned for it.
/// </summary>
public enum SpChangeType
{
    Unknown,
    Add,
    Update,
    Delete,
    Rename,
    Move,
    SystemUpdate,
    InvalidToken
}
