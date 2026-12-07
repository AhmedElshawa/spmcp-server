using SPMCP.Indexer.ChangeTracking;

namespace SPMCP.Tests;

public class IndexerChangeClassificationTests
{
    private static SpChangeRow Row(int itemId, SpChangeType type, string? fileLeafRef = null, string? fileRef = null, bool isFolder = false, bool hasRowData = true) =>
        new(itemId, UniqueId: null, type, fileLeafRef, fileRef, isFolder, hasRowData);

    [Fact]
    public void NewDocument_NotPreviouslyKnown_ClassifiesAsIndexWithAddedSemantics()
    {
        var row = Row(10, SpChangeType.Add, "New.pdf", "Documents/New.pdf");
        var previous = new Dictionary<int, string>();

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Index, result.Action);
        Assert.Null(result.OldUrl);
        Assert.Equal("Documents/New.pdf", result.NewUrl);
    }

    [Fact]
    public void ModifiedDocument_SameUrl_ClassifiesAsIndexWithModifiedSemantics()
    {
        var row = Row(11, SpChangeType.Update, "Existing.pdf", "Documents/Existing.pdf");
        var previous = new Dictionary<int, string> { [11] = "Documents/Existing.pdf" };

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Index, result.Action);
        Assert.Equal("Documents/Existing.pdf", result.OldUrl);
        Assert.Equal("Documents/Existing.pdf", result.NewUrl);
    }

    [Fact]
    public void DeletedDocument_PreviouslyKnown_ClassifiesAsDelete()
    {
        var row = Row(12, SpChangeType.Delete, hasRowData: false);
        var previous = new Dictionary<int, string> { [12] = "Documents/Gone.pdf" };

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Delete, result.Action);
        Assert.Equal("Documents/Gone.pdf", result.OldUrl);
    }

    [Fact]
    public void DeletedDocument_NeverIndexed_ClassifiesAsSkip()
    {
        var row = Row(13, SpChangeType.Delete, hasRowData: false);
        var previous = new Dictionary<int, string>();

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Skip, result.Action);
    }

    [Fact]
    public void RenamedDocument_UrlChangedUnderKnownItemId_ClassifiesAsRenameThenIndex()
    {
        var row = Row(14, SpChangeType.Rename, "Renamed.pdf", "Documents/Renamed.pdf");
        var previous = new Dictionary<int, string> { [14] = "Documents/Original.pdf" };

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.RenameThenIndex, result.Action);
        Assert.Equal("Documents/Original.pdf", result.OldUrl);
        Assert.Equal("Documents/Renamed.pdf", result.NewUrl);
    }

    [Fact]
    public void MovedDocument_UrlChangedUnderKnownItemId_ClassifiesAsRenameThenIndex()
    {
        var row = Row(15, SpChangeType.Move, "Doc.pdf", "Documents/NewFolder/Doc.pdf");
        var previous = new Dictionary<int, string> { [15] = "Documents/OldFolder/Doc.pdf" };

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.RenameThenIndex, result.Action);
        Assert.Equal("Documents/OldFolder/Doc.pdf", result.OldUrl);
        Assert.Equal("Documents/NewFolder/Doc.pdf", result.NewUrl);
    }

    [Fact]
    public void FolderRow_AlwaysSkipped()
    {
        var row = Row(16, SpChangeType.Add, "SubFolder", "Documents/SubFolder", isFolder: true);
        var previous = new Dictionary<int, string>();

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Skip, result.Action);
    }

    [Fact]
    public void ChangedItemWithNoRowData_AndNotDelete_ClassifiesAsSkip()
    {
        // e.g. a change event reported as Update but with no row returned -- cannot safely act
        // without knowing the current URL.
        var row = Row(17, SpChangeType.Update, hasRowData: false);
        var previous = new Dictionary<int, string> { [17] = "Documents/Known.pdf" };

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Skip, result.Action);
    }

    [Fact]
    public void ArabicFilename_ClassifiesNormallyAsIndex()
    {
        var row = Row(18, SpChangeType.Add, "مستند.docx", "Documents/مستند.docx");
        var previous = new Dictionary<int, string>();

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Index, result.Action);
        Assert.Equal("Documents/مستند.docx", result.NewUrl);
    }
}
