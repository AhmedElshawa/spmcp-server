using System.Text.Json;
using Microsoft.Extensions.Logging;

namespace SPMCP.Indexer.ChangeTracking;

/// <summary>
/// Persists and loads the incremental-crawl checkpoint. Writes are atomic (temp file + rename);
/// an exclusive OS-level lock on a sibling file prevents a second indexer instance from advancing
/// the same checkpoint concurrently.
/// </summary>
public sealed class CheckpointStore : IDisposable
{
    private readonly string _path;
    private readonly string _lockPath;
    private FileStream? _lockStream;

    public CheckpointStore(string path)
    {
        _path = path;
        _lockPath = path + ".lock";
    }

    /// <summary>
    /// Acquires an exclusive, process-held lock on the checkpoint. Must succeed before any crawl
    /// cycle runs. Throws if another process already holds the lock.
    /// </summary>
    public void AcquireExclusiveLock()
    {
        var dir = Path.GetDirectoryName(_lockPath);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        try
        {
            // FileShare.None: a second process opening the same path fails immediately rather than
            // silently sharing access, so two indexer instances can never both believe they own
            // the checkpoint.
            _lockStream = new FileStream(_lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None);
        }
        catch (IOException ex)
        {
            throw new InvalidOperationException(
                $"Could not acquire exclusive checkpoint lock at '{_lockPath}'. Another indexer instance may already be running against this checkpoint.", ex);
        }
    }

    public void Dispose()
    {
        _lockStream?.Dispose();
        _lockStream = null;
    }

    /// <summary>
    /// Loads the checkpoint, validating its format and the expected list identity. Returns null
    /// (triggering a full-crawl bootstrap) if the file is missing, unreadable, malformed, or
    /// belongs to a different list GUID than currently configured -- e.g. the library was deleted
    /// and recreated with the same title but a new GUID.
    /// </summary>
    public IndexerCheckpoint? Load(string expectedListId, ILogger logger)
    {
        if (!File.Exists(_path)) return null;

        try
        {
            var json = File.ReadAllText(_path);
            var checkpoint = JsonSerializer.Deserialize<IndexerCheckpoint>(json);
            if (checkpoint == null)
            {
                logger.LogWarning("Checkpoint file '{Path}' deserialized to null; treating as absent.", _path);
                return null;
            }
            if (checkpoint.Version != 1)
            {
                logger.LogWarning("Checkpoint file '{Path}' has unsupported version {Version}; treating as absent.", _path, checkpoint.Version);
                return null;
            }
            if (!string.Equals(checkpoint.ListId, expectedListId, StringComparison.OrdinalIgnoreCase))
            {
                logger.LogWarning(
                    "Checkpoint file '{Path}' is for list {StoredListId} but the configured library currently resolves to {ExpectedListId}; treating as absent (full reconciliation required).",
                    _path, checkpoint.ListId, expectedListId);
                return null;
            }
            if (string.IsNullOrEmpty(checkpoint.ChangeToken))
            {
                logger.LogWarning("Checkpoint file '{Path}' has no change token; treating as absent.", _path);
                return null;
            }
            return checkpoint;
        }
        catch (Exception ex)
        {
            logger.LogWarning(ex, "Failed to read/parse checkpoint file '{Path}'; treating as absent.", _path);
            return null;
        }
    }

    /// <summary>
    /// Atomically persists the checkpoint: write to a temp file in the same directory, then rename
    /// over the real path. A reader can never observe a partially written checkpoint, and a crash
    /// mid-write leaves the previous checkpoint intact.
    /// </summary>
    public void Save(IndexerCheckpoint checkpoint)
    {
        var dir = Path.GetDirectoryName(_path);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        var tempPath = _path + ".tmp-" + Guid.NewGuid().ToString("N");
        var json = JsonSerializer.Serialize(checkpoint, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(tempPath, json);
        File.Move(tempPath, _path, overwrite: true);
    }
}
