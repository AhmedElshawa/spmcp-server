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

        var (files, next) = SpSvc.ParseDocumentsPage(Parse(json));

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

        var (files, _) = SpSvc.ParseDocumentsPage(Parse(json));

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

        var (files, _) = SpSvc.ParseDocumentsPage(Parse(json));

        var file = Assert.Single(files);
        Assert.Equal("Doc.pdf", file.Title);
    }

    // A non-folder row with no expanded File object must raise, not be skipped -- it previously
    // was swallowed by a blanket per-item try/catch, which is how "Found 0 files" happened despite
    // 24 live documents.
    [Fact]
    public void ParseDocumentsPage_NonFolderRowMissingFile_Throws()
    {
        var json = """
        { "d": { "results": [ { "Id": 7, "FSObjType": "0" } ] } }
        """;

        var ex = Assert.Throws<SharePointEnumerationException>(() => SpSvc.ParseDocumentsPage(Parse(json)));
        Assert.Contains("7", ex.Message);
    }

    [Fact]
    public void ParseDocumentsPage_FileMissingNameOrServerRelativeUrl_Throws()
    {
        var json = """
        { "d": { "results": [ { "Id": 9, "FSObjType": "0", "File": { "Name": "Doc.pdf" } } ] } }
        """;

        Assert.Throws<SharePointEnumerationException>(() => SpSvc.ParseDocumentsPage(Parse(json)));
    }

    [Fact]
    public void ParseDocumentsPage_FileWithEmptyNameAndPath_Throws()
    {
        var json = """
        { "d": { "results": [ { "Id": 10, "FSObjType": "0", "File": { "Name": "", "ServerRelativeUrl": "" } } ] } }
        """;

        Assert.Throws<SharePointEnumerationException>(() => SpSvc.ParseDocumentsPage(Parse(json)));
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

        var (_, next) = SpSvc.ParseDocumentsPage(Parse(json));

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

        var (files, _) = SpSvc.ParseDocumentsPage(Parse(json));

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

        var (files, next) = SpSvc.ParseDocumentsPage(Parse(json));

        Assert.Empty(files);
        Assert.Null(next);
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
}

