using System.Text.Json;
// SPMCP.Server also declares a global-namespace "SharePointService" type, which shadows
// SPMCP.Indexer.SharePointService for an unqualified reference once both projects are
// referenced by this test project. An alias named "SharePointService" itself is also rejected
// (CS0576: it collides with the global-namespace type), so alias to a distinct name instead.
using SpSvc = SPMCP.Indexer.SharePointService;
using SharePointEnumerationException = SPMCP.Indexer.SharePointEnumerationException;

namespace SPMCP.Tests;

public class SharePointDocumentEnumerationTests
{
    private static JsonDocument Parse(string json) => JsonDocument.Parse(json);

    // Shape independently verified against the live SharePoint REST API using
    // $select=Id,File/Name,File/ServerRelativeUrl&$expand=File (the query that returned all 24
    // documents when FileLeafRef/FileRef silently failed).
    [Fact]
    public void ParseDocumentsPage_VerboseResponseWithNestedFile_ReturnsDocument()
    {
        var json = """
        {
          "d": {
            "results": [
              {
                "Id": 1,
                "GUID": "{11111111-1111-1111-1111-111111111111}",
                "FSObjType": "0",
                "File": { "Name": "Report.docx", "ServerRelativeUrl": "/sites/team/Documents/Report.docx" }
              }
            ]
          }
        }
        """;

        var (files, next, _) = SpSvc.ParseDocumentsPage(Parse(json));

        var file = Assert.Single(files);
        Assert.Equal("Report.docx", file.Title);
        Assert.Equal("/sites/team/Documents/Report.docx", file.ServerRelativeUrl);
        Assert.Equal(1, file.ItemId);
        Assert.Equal("{11111111-1111-1111-1111-111111111111}", file.UniqueId);
        Assert.Null(next);
    }

    [Fact]
    public void ParseDocumentsPage_TwentyFourDocuments_EnumeratesAll()
    {
        var items = string.Join(",", Enumerable.Range(1, 24).Select(i => $$"""
            {
              "Id": {{i}},
              "GUID": "{{{Guid.Empty}}}",
              "FSObjType": "0",
              "File": { "Name": "Doc{{i}}.pdf", "ServerRelativeUrl": "/sites/team/Documents/Doc{{i}}.pdf" }
            }
            """));
        var json = $$"""{ "d": { "results": [{{items}}] } }""";

        var (files, _, _) = SpSvc.ParseDocumentsPage(Parse(json));

        Assert.Equal(24, files.Count);
        Assert.All(files, f => Assert.False(string.IsNullOrEmpty(f.ServerRelativeUrl)));
    }

    [Fact]
    public void ParseDocumentsPage_FolderRow_IsSkipped()
    {
        var json = """
        {
          "d": {
            "results": [
              { "Id": 1, "FSObjType": "1" },
              {
                "Id": 2,
                "FSObjType": "0",
                "File": { "Name": "Doc.pdf", "ServerRelativeUrl": "/sites/team/Documents/Doc.pdf" }
              }
            ]
          }
        }
        """;

        var (files, _, _) = SpSvc.ParseDocumentsPage(Parse(json));

        var file = Assert.Single(files);
        Assert.Equal("Doc.pdf", file.Title);
    }

    // A non-folder row with no expanded File object no longer throws and aborts the whole page --
    // it is recorded as a parse failure and skipped, so other valid rows on the same page are
    // still returned. The caller (GetAllDocumentsAsync/RunFullCrawlCycleAsync) still fails the
    // cycle closed whenever any parse failure is reported.
    [Fact]
    public void ParseDocumentsPage_NonFolderRowMissingFile_RecordsParseFailureAndIsSkipped()
    {
        var json = """
        { "d": { "results": [ { "Id": 7, "FSObjType": "0" } ] } }
        """;

        var (files, _, failures) = SpSvc.ParseDocumentsPage(Parse(json));

        Assert.Empty(files);
        var failure = Assert.Single(failures);
        Assert.Equal(7, failure.ItemId);
        Assert.Contains("File", failure.Reason);
    }

    [Fact]
    public void ParseDocumentsPage_FileMissingNameOrServerRelativeUrl_RecordsParseFailureAndIsSkipped()
    {
        var json = """
        { "d": { "results": [ { "Id": 9, "FSObjType": "0", "File": { "Name": "Doc.pdf" } } ] } }
        """;

        var (files, _, failures) = SpSvc.ParseDocumentsPage(Parse(json));

        Assert.Empty(files);
        var failure = Assert.Single(failures);
        Assert.Equal(9, failure.ItemId);
    }

    [Fact]
    public void ParseDocumentsPage_FileWithEmptyNameAndPath_RecordsParseFailureAndIsSkipped()
    {
        var json = """
        { "d": { "results": [ { "Id": 10, "FSObjType": "0", "File": { "Name": "", "ServerRelativeUrl": "" } } ] } }
        """;

        var (files, _, failures) = SpSvc.ParseDocumentsPage(Parse(json));

        Assert.Empty(files);
        var failure = Assert.Single(failures);
        Assert.Equal(10, failure.ItemId);
    }

    [Fact]
    public void ParseDocumentsPage_MissingRootDProperty_Throws()
    {
        var json = """{ "notD": {} }""";

        Assert.Throws<SharePointEnumerationException>(() => SpSvc.ParseDocumentsPage(Parse(json)));
    }

    [Fact]
    public void ParseDocumentsPage_NextLink_IsReturnedForPagination()
    {
        var json = """
        {
          "d": {
            "results": [
              {
                "Id": 1,
                "FSObjType": "0",
                "File": { "Name": "Doc.pdf", "ServerRelativeUrl": "/sites/team/Documents/Doc.pdf" }
              }
            ],
            "__next": "https://sp.internal/_api/web/lists/getbytitle('Documents')/items?$skiptoken=Paged%3dTRUE%26p_ID%3d1"
          }
        }
        """;

        var (_, next, _) = SpSvc.ParseDocumentsPage(Parse(json));

        Assert.Equal("https://sp.internal/_api/web/lists/getbytitle('Documents')/items?$skiptoken=Paged%3dTRUE%26p_ID%3d1", next);
    }

    [Fact]
    public void ParseDocumentsPage_ArabicFilename_IsPreserved()
    {
        var json = """
        {
          "d": {
            "results": [
              {
                "Id": 3,
                "FSObjType": "0",
                "File": { "Name": "\u062a\u0642\u0631\u064a\u0631.pdf", "ServerRelativeUrl": "/sites/team/Documents/\u062a\u0642\u0631\u064a\u0631.pdf" }
              }
            ]
          }
        }
        """;

        var (files, _, _) = SpSvc.ParseDocumentsPage(Parse(json));

        var file = Assert.Single(files);
        Assert.Equal("تقرير.pdf", file.Title);
        Assert.Equal("/sites/team/Documents/تقرير.pdf", file.ServerRelativeUrl);
    }

    [Fact]
    public void ParseDocumentsPage_NoResultsProperty_ReturnsEmptyListWithoutThrowing()
    {
        // A page with zero items omits the "results" array entirely under odata=verbose; this is
        // a valid empty page, distinct from a malformed response (missing "d").
        var json = """{ "d": {} }""";

        var (files, next, _) = SpSvc.ParseDocumentsPage(Parse(json));

        Assert.Empty(files);
        Assert.Null(next);
    }

    // Defect: a live response returned Id and FSObjType as JSON Numbers rather than Strings on at
    // least some pages, and the previous unconditional GetString() calls threw
    // InvalidOperationException ("... requires String but target is Number"), aborting enumeration
    // entirely. Numeric Id/FSObjType must parse without throwing.
    [Fact]
    public void ParseDocumentsPage_NumericIdAndFSObjType_ParsesWithoutThrowing()
    {
        var json = """
        {
          "d": {
            "results": [
              {
                "Id": 42,
                "GUID": "{22222222-2222-2222-2222-222222222222}",
                "FSObjType": 0,
                "File": { "Name": "Numeric.docx", "ServerRelativeUrl": "/sites/team/Documents/Numeric.docx" }
              }
            ]
          }
        }
        """;

        var (files, _, failures) = SpSvc.ParseDocumentsPage(Parse(json));

        Assert.Empty(failures);
        var file = Assert.Single(files);
        Assert.Equal(42, file.ItemId);
        Assert.Equal("{22222222-2222-2222-2222-222222222222}", file.UniqueId);
        Assert.Equal("Numeric.docx", file.Title);
    }

    [Fact]
    public void ParseDocumentsPage_NumericFolderMarker_SkipsFolderRow()
    {
        // FSObjType as a JSON Number 1 (folder) rather than the String "1" seen elsewhere.
        var json = """
        {
          "d": {
            "results": [
              { "Id": 1, "FSObjType": 1 },
              {
                "Id": 2,
                "FSObjType": 0,
                "File": { "Name": "Doc.pdf", "ServerRelativeUrl": "/sites/team/Documents/Doc.pdf" }
              }
            ]
          }
        }
        """;

        var (files, _, failures) = SpSvc.ParseDocumentsPage(Parse(json));

        Assert.Empty(failures);
        var file = Assert.Single(files);
        Assert.Equal("Doc.pdf", file.Title);
    }

    [Fact]
    public void ParseDocumentsPage_MixedNumericAndStringIdAcrossRows_EnumeratesAllAndParsesNeitherAsFailure()
    {
        // Representative page combining a JSON-number Id/FSObjType row with a JSON-string one, as
        // seen on different pages from the same live library.
        var json = """
        {
          "d": {
            "results": [
              {
                "Id": 1,
                "GUID": "{11111111-1111-1111-1111-111111111111}",
                "FSObjType": 0,
                "File": { "Name": "One.pdf", "ServerRelativeUrl": "/sites/team/Documents/One.pdf" }
              },
              {
                "Id": "2",
                "GUID": "{22222222-2222-2222-2222-222222222222}",
                "FSObjType": "0",
                "File": { "Name": "Two.pdf", "ServerRelativeUrl": "/sites/team/Documents/Two.pdf" }
              }
            ]
          }
        }
        """;

        var (files, _, failures) = SpSvc.ParseDocumentsPage(Parse(json));

        Assert.Empty(failures);
        Assert.Equal(2, files.Count);
        Assert.Equal(1, files[0].ItemId);
        Assert.Equal(2, files[1].ItemId);
    }

    // IsUnderSecurePath: per-document safeguard used by GetAllDocumentsAsync and
    // ApplyIncrementalChangesAsync, independent of the startup overlap guard
    // (IndexerWorker.CrawlRootOverlapsSecureSite). Exercises a path directly under the secured
    // site and an Arabic-named path under it, matching the real root-site-collection +
    // /sites/secured topology reported for this environment.

    [Fact]
    public void IsUnderSecurePath_PathUnderSecureSite_ReturnsTrue()
    {
        Assert.True(SpSvc.IsUnderSecurePath(
            "/sites/secured/Documents/confidential.docx",
            "http://dsp.italynorth.cloudapp.azure.com/sites/secured"));
    }

    [Fact]
    public void IsUnderSecurePath_ArabicNamedPathUnderSecureSite_ReturnsTrue()
    {
        Assert.True(SpSvc.IsUnderSecurePath(
            "/sites/secured/Documents/تقرير.pdf",
            "http://dsp.italynorth.cloudapp.azure.com/sites/secured"));
    }

    [Fact]
    public void IsUnderSecurePath_PathOutsideSecureSite_ReturnsFalse()
    {
        Assert.False(SpSvc.IsUnderSecurePath(
            "/Documents/Report.docx",
            "http://dsp.italynorth.cloudapp.azure.com/sites/secured"));
    }

    [Fact]
    public void IsUnderSecurePath_NoSecureSiteConfigured_ReturnsFalse()
    {
        Assert.False(SpSvc.IsUnderSecurePath("/sites/secured/Documents/confidential.docx", null));
        Assert.False(SpSvc.IsUnderSecurePath("/sites/secured/Documents/confidential.docx", ""));
    }

    [Fact]
    public void IsUnderSecurePath_SimilarButDistinctSitePrefix_ReturnsFalse()
    {
        // "/sites/secured-archive" must not be treated as under "/sites/secured" merely because
        // it shares a string prefix without a path separator boundary.
        Assert.False(SpSvc.IsUnderSecurePath(
            "/sites/secured-archive/Documents/Report.docx",
            "http://dsp.italynorth.cloudapp.azure.com/sites/secured"));
    }

    // NormalizeServerRelativePath: the boundary where SharePoint change-row FileRef values (which
    // arrive without a leading slash) and already-canonical full-crawl ServerRelativeUrl values
    // converge on one identity used for downloads, IsUnderSecurePath, and checkpoint itemUrls.

    [Fact]
    public void NormalizeServerRelativePath_MissingLeadingSlash_AddsOne()
    {
        Assert.Equal("/Shared Documents/Test Document for crawl.docx",
            SpSvc.NormalizeServerRelativePath("Shared Documents/Test Document for crawl.docx"));
    }

    [Fact]
    public void NormalizeServerRelativePath_AlreadyHasLeadingSlash_IsUnchanged()
    {
        Assert.Equal("/Shared Documents/Test Document for crawl.docx",
            SpSvc.NormalizeServerRelativePath("/Shared Documents/Test Document for crawl.docx"));
    }

    [Fact]
    public void NormalizeServerRelativePath_EncodedSpaces_PreservedVerbatim()
    {
        Assert.Equal("/Shared%20Documents/Test%20Document.docx",
            SpSvc.NormalizeServerRelativePath("Shared%20Documents/Test%20Document.docx"));
    }

    [Fact]
    public void NormalizeServerRelativePath_ArabicFilename_PreservedVerbatim()
    {
        Assert.Equal("/Documents/تقرير.pdf", SpSvc.NormalizeServerRelativePath("Documents/تقرير.pdf"));
    }

    [Fact]
    public void NormalizeServerRelativePath_UnicodeFilename_PreservedVerbatim()
    {
        Assert.Equal("/Documents/報告書_最終版.pdf", SpSvc.NormalizeServerRelativePath("Documents/報告書_最終版.pdf"));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void NormalizeServerRelativePath_NullOrEmpty_ReturnsNull(string? input)
    {
        Assert.Null(SpSvc.NormalizeServerRelativePath(input));
    }

    [Theory]
    [InlineData("../../etc/passwd")]
    [InlineData("Documents/../../../etc/passwd")]
    [InlineData("Documents/%2e%2e/%2e%2e/etc/passwd")]
    [InlineData("http://evil.example.com/Documents/x.docx")]
    [InlineData("https://sp.internal/Documents/x.docx")]
    [InlineData("//evil.example.com/Documents/x.docx")]
    [InlineData(@"\\evil.example.com\Documents\x.docx")]
    public void NormalizeServerRelativePath_MalformedTraversalOrUnexpectedHost_ReturnsNull(string input)
    {
        Assert.Null(SpSvc.NormalizeServerRelativePath(input));
    }
}

