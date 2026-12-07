using SPMCP.Indexer.ChangeTracking;

namespace SPMCP.Tests;

public class IndexerChangeClassificationTests
{
    private static SpChangeRow Row(int itemId, SpChangeType type, string? fileLeafRef = null, string? fileRef = null, bool isFolder = false, bool hasRowData = true) =>
        new(itemId, UniqueId: null, type, fileLeafRef, fileRef, isFolder, hasRowData);

    [Fact]
    public void NewDocument_NotPreviouslyKnown_ClassifiesAsIndexWithAddedSemantics()
    {
        // row.FileRef arrives as SharePoint's ows_FileRef shape (no leading slash); NewUrl must be
        // the canonical server-relative form the downloader/security check actually need.
        var row = Row(10, SpChangeType.Add, "New.pdf", "Documents/New.pdf");
        var previous = new Dictionary<int, string>();

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Index, result.Action);
        Assert.Null(result.OldUrl);
        Assert.Equal("/Documents/New.pdf", result.NewUrl);
    }

    [Fact]
    public void ModifiedDocument_SameUrl_ClassifiesAsIndexWithModifiedSemantics()
    {
        // previousUrl reflects what the checkpoint actually stores -- the already-canonical
        // leading-slash form recorded from a prior full crawl or successful incremental apply --
        // while row.FileRef is still the slash-less change-tracking shape. Once both sides are
        // compared in canonical form they must match as "same document", not a rename.
        var row = Row(11, SpChangeType.Update, "Existing.pdf", "Documents/Existing.pdf");
        var previous = new Dictionary<int, string> { [11] = "/Documents/Existing.pdf" };

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Index, result.Action);
        Assert.Equal("/Documents/Existing.pdf", result.OldUrl);
        Assert.Equal("/Documents/Existing.pdf", result.NewUrl);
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
        var previous = new Dictionary<int, string> { [14] = "/Documents/Original.pdf" };

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.RenameThenIndex, result.Action);
        Assert.Equal("/Documents/Original.pdf", result.OldUrl);
        Assert.Equal("/Documents/Renamed.pdf", result.NewUrl);
    }

    [Fact]
    public void MovedDocument_UrlChangedUnderKnownItemId_ClassifiesAsRenameThenIndex()
    {
        var row = Row(15, SpChangeType.Move, "Doc.pdf", "Documents/NewFolder/Doc.pdf");
        var previous = new Dictionary<int, string> { [15] = "/Documents/OldFolder/Doc.pdf" };

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.RenameThenIndex, result.Action);
        Assert.Equal("/Documents/OldFolder/Doc.pdf", result.OldUrl);
        Assert.Equal("/Documents/NewFolder/Doc.pdf", result.NewUrl);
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
        Assert.Equal("/Documents/مستند.docx", result.NewUrl);
    }

    [Fact]
    public void ChangeRowPath_AlreadyHasLeadingSlash_RemainsUnchanged()
    {
        var row = Row(19, SpChangeType.Add, "Already.pdf", "/Documents/Already.pdf");
        var previous = new Dictionary<int, string>();

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Index, result.Action);
        Assert.Equal("/Documents/Already.pdf", result.NewUrl);
    }

    [Fact]
    public void ChangeRowPath_EncodedSpaces_PreservedVerbatimWithLeadingSlashAdded()
    {
        var row = Row(20, SpChangeType.Add, "Test Document.docx", "Shared%20Documents/Test%20Document.docx");
        var previous = new Dictionary<int, string>();

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Index, result.Action);
        Assert.Equal("/Shared%20Documents/Test%20Document.docx", result.NewUrl);
    }

    [Fact]
    public void ChangeRowPath_UnderSecuredOriginalSite_NormalizedIdentityIsDetectedAsSecure()
    {
        // The change row's FileRef (no leading slash) must normalize to the same identity
        // IsUnderSecurePath checks, so a renamed/moved-in document that lands under the secured
        // site is still caught even though it arrived via the slash-less change-tracking shape.
        var row = Row(21, SpChangeType.Add, "confidential.docx", "sites/secured/Documents/confidential.docx");
        var previous = new Dictionary<int, string>();

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Index, result.Action);
        Assert.True(SPMCP.Indexer.SharePointService.IsUnderSecurePath(
            result.NewUrl, "http://dsp.italynorth.cloudapp.azure.com/sites/secured"));
    }

    [Theory]
    [InlineData("../../etc/passwd")]
    [InlineData("Documents/../../../etc/passwd")]
    [InlineData("Documents/%2e%2e/%2e%2e/etc/passwd")]
    [InlineData("http://evil.example.com/Documents/x.docx")]
    [InlineData("//evil.example.com/Documents/x.docx")]
    [InlineData(@"\\evil.example.com\Documents\x.docx")]
    public void ChangeRowPath_MalformedOrTraversalOrUnexpectedHost_ClassifiesAsSkip(string maliciousFileRef)
    {
        var row = Row(22, SpChangeType.Add, "x.docx", maliciousFileRef);
        var previous = new Dictionary<int, string>();

        var result = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(IndexerWorker.ChangeAction.Skip, result.Action);
        Assert.Null(result.NewUrl);
    }

    [Fact]
    public void FailedDownloadRow_ReclassifiedIdenticallyOnRetry_WhenItemUrlsUnchanged()
    {
        // ApplyIncrementalChangesAsync only writes itemUrls[row.ItemId] after ProcessDocumentAsync
        // succeeds; a failed download therefore leaves previousItemUrls exactly as it was, so the
        // same row must classify identically (same Action/NewUrl) on a retry next cycle rather
        // than silently being skipped or treated as already applied.
        var row = Row(23, SpChangeType.Add, "Retry.pdf", "Documents/Retry.pdf");
        var previous = new Dictionary<int, string>();

        var firstAttempt = IndexerWorker.ClassifyChange(row, previous);
        // previous is intentionally NOT updated here, simulating a failed download that never
        // reached the itemUrls[row.ItemId] = classified.NewUrl assignment.
        var retryAttempt = IndexerWorker.ClassifyChange(row, previous);

        Assert.Equal(firstAttempt.Action, retryAttempt.Action);
        Assert.Equal(firstAttempt.NewUrl, retryAttempt.NewUrl);
        Assert.Equal(IndexerWorker.ChangeAction.Index, retryAttempt.Action);
    }
}
