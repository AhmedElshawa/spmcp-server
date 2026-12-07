using Microsoft.Extensions.Logging.Abstractions;
using SPMCP.Indexer.ChangeTracking;

namespace SPMCP.Tests;

public class CheckpointStoreTests : IDisposable
{
    private readonly string _dir;
    private readonly string _path;

    public CheckpointStoreTests()
    {
        _dir = Path.Combine(Path.GetTempPath(), "spmcp-ckpt-tests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_dir);
        _path = Path.Combine(_dir, "indexer-checkpoint.json");
    }

    public void Dispose()
    {
        try { Directory.Delete(_dir, recursive: true); } catch { /* best-effort cleanup */ }
    }

    [Fact]
    public void Load_MissingFile_ReturnsNull()
    {
        var store = new CheckpointStore(_path);

        var loaded = store.Load("list-1", NullLogger.Instance);

        Assert.Null(loaded);
    }

    [Fact]
    public void SaveThenLoad_RoundTripsAllFields()
    {
        var store = new CheckpointStore(_path);
        var checkpoint = new IndexerCheckpoint
        {
            Version = 1,
            ListId = "list-1",
            ListTitle = "Documents",
            ChangeToken = "tok-abc",
            LastSuccessfulCycleUtc = DateTime.UtcNow,
            ItemUrls = new Dictionary<int, string> { [1] = "Documents/A.pdf", [2] = "Documents/B.pdf" }
        };

        store.Save(checkpoint);
        var loaded = store.Load("list-1", NullLogger.Instance);

        Assert.NotNull(loaded);
        Assert.Equal("tok-abc", loaded!.ChangeToken);
        Assert.Equal("list-1", loaded.ListId);
        Assert.Equal(2, loaded.ItemUrls.Count);
        Assert.Equal("Documents/A.pdf", loaded.ItemUrls[1]);
    }

    [Fact]
    public void Save_DoesNotLeaveTempFileBehind()
    {
        var store = new CheckpointStore(_path);
        store.Save(new IndexerCheckpoint { Version = 1, ListId = "list-1", ChangeToken = "tok-1" });

        var filesInDir = Directory.GetFiles(_dir);

        Assert.Single(filesInDir);
        Assert.Equal(_path, filesInDir[0]);
    }

    [Fact]
    public void Load_MismatchedListId_ReturnsNullTriggeringFullReconciliation()
    {
        var store = new CheckpointStore(_path);
        store.Save(new IndexerCheckpoint { Version = 1, ListId = "old-list", ChangeToken = "tok-1" });

        var loaded = store.Load("new-list", NullLogger.Instance);

        Assert.Null(loaded);
    }

    [Fact]
    public void Load_UnsupportedVersion_ReturnsNull()
    {
        var store = new CheckpointStore(_path);
        File.WriteAllText(_path, """{"Version":99,"ListId":"list-1","ChangeToken":"tok-1"}""");

        var loaded = store.Load("list-1", NullLogger.Instance);

        Assert.Null(loaded);
    }

    [Fact]
    public void Load_MissingChangeToken_ReturnsNull()
    {
        var store = new CheckpointStore(_path);
        File.WriteAllText(_path, """{"Version":1,"ListId":"list-1"}""");

        var loaded = store.Load("list-1", NullLogger.Instance);

        Assert.Null(loaded);
    }

    [Fact]
    public void Load_MalformedJson_ReturnsNullInsteadOfThrowing()
    {
        var store = new CheckpointStore(_path);
        File.WriteAllText(_path, "{ not valid json");

        var loaded = store.Load("list-1", NullLogger.Instance);

        Assert.Null(loaded);
    }

    [Fact]
    public void AcquireExclusiveLock_SecondInstance_ThrowsWhileFirstHoldsLock()
    {
        using var store1 = new CheckpointStore(_path);
        store1.AcquireExclusiveLock();

        var store2 = new CheckpointStore(_path);
        Assert.Throws<InvalidOperationException>(() => store2.AcquireExclusiveLock());
    }

    [Fact]
    public void AcquireExclusiveLock_AfterDispose_CanBeReacquired()
    {
        var store1 = new CheckpointStore(_path);
        store1.AcquireExclusiveLock();
        store1.Dispose();

        var store2 = new CheckpointStore(_path);
        var ex = Record.Exception(() => store2.AcquireExclusiveLock());

        Assert.Null(ex);
        store2.Dispose();
    }

    [Fact]
    public void SimulatedRestart_LoadReflectsLastSavedCheckpointAcrossNewStoreInstance()
    {
        var store1 = new CheckpointStore(_path);
        store1.Save(new IndexerCheckpoint { Version = 1, ListId = "list-1", ChangeToken = "tok-before-restart", ItemUrls = new() { [5] = "Documents/E.pdf" } });

        // A fresh CheckpointStore instance simulates the indexer process restarting.
        var store2 = new CheckpointStore(_path);
        var loaded = store2.Load("list-1", NullLogger.Instance);

        Assert.NotNull(loaded);
        Assert.Equal("tok-before-restart", loaded!.ChangeToken);
        Assert.Equal("Documents/E.pdf", loaded.ItemUrls[5]);
    }
}
