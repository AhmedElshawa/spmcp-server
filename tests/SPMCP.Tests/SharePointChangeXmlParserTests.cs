using SPMCP.Indexer.ChangeTracking;

namespace SPMCP.Tests;

public class SharePointChangeXmlParserTests
{
    // Shape confirmed live against the lab SharePoint Server environment: no rows, no Changes/Id
    // entries, LastChangeToken unchanged from the supplied value.
    [Fact]
    public void Parse_NoChangeResponse_ReturnsNoRowsAndUnchangedToken()
    {
        var xml = """
        <GetListItemChangesSinceTokenResult xmlns:rs='urn:schemas-microsoft-com:rowset' xmlns:z='#RowsetSchema'>
          <listitems>
            <Changes LastChangeToken="1;3;8e441157-8bd4-41bd-b9b3-1e57f5688acd;638700000000000000;123" />
          </listitems>
        </GetListItemChangesSinceTokenResult>
        """;

        var result = SharePointChangeXmlParser.Parse(xml);

        Assert.Equal("1;3;8e441157-8bd4-41bd-b9b3-1e57f5688acd;638700000000000000;123", result.LastChangeToken);
        Assert.Empty(result.Rows);
        Assert.False(result.TokenInvalid);
    }

    // Shape confirmed live: a document addition produces a rowset row whose ows_FileLeafRef is a
    // SharePoint lookup-style value "25;#Test Document for crawl.docx".
    [Fact]
    public void Parse_DocumentAddition_StripsLookupStylePrefixAndClassifiesAsAdd()
    {
        var xml = """
        <GetListItemChangesSinceTokenResult xmlns:rs='urn:schemas-microsoft-com:rowset' xmlns:z='#RowsetSchema'>
          <listitems>
            <Changes LastChangeToken="1;3;8e441157-8bd4-41bd-b9b3-1e57f5688acd;638700000000000001;124">
              <Id ChangeType="Add" UniqueId="{6A866FF3-0C79-49B4-B5E4-679FB59337CA}">25</Id>
            </Changes>
            <rs:data ItemCount="1">
              <z:row ows_ID="25" ows_UniqueId="{6A866FF3-0C79-49B4-B5E4-679FB59337CA}" ows_FSObjType="0" ows_FileLeafRef="25;#Test Document for crawl.docx" ows_FileRef="25;#Documents/Test Document for crawl.docx" />
            </rs:data>
          </listitems>
        </GetListItemChangesSinceTokenResult>
        """;

        var result = SharePointChangeXmlParser.Parse(xml);

        var row = Assert.Single(result.Rows);
        Assert.Equal(25, row.ItemId);
        Assert.Equal(SpChangeType.Add, row.ChangeType);
        Assert.Equal("Test Document for crawl.docx", row.FileLeafRef);
        Assert.Equal("Documents/Test Document for crawl.docx", row.FileRef);
        Assert.Equal("6A866FF3-0C79-49B4-B5E4-679FB59337CA", row.UniqueId);
        Assert.True(row.HasRowData);
        Assert.False(row.IsFolder);
    }

    // Shape confirmed live: a deletion is a bare Changes/Id ChangeType="Delete" event with NO
    // matching rowset row at all.
    [Fact]
    public void Parse_DocumentDeletion_SurfacesRowWithNoRowData()
    {
        var xml = """
        <GetListItemChangesSinceTokenResult xmlns:rs='urn:schemas-microsoft-com:rowset' xmlns:z='#RowsetSchema'>
          <listitems>
            <Changes LastChangeToken="1;3;8e441157-8bd4-41bd-b9b3-1e57f5688acd;638700000000000002;125">
              <Id ChangeType="Delete" UniqueId="{6A866FF3-0C79-49B4-B5E4-679FB59337CA}">25</Id>
            </Changes>
          </listitems>
        </GetListItemChangesSinceTokenResult>
        """;

        var result = SharePointChangeXmlParser.Parse(xml);

        var row = Assert.Single(result.Rows);
        Assert.Equal(25, row.ItemId);
        Assert.Equal(SpChangeType.Delete, row.ChangeType);
        Assert.False(row.HasRowData);
        Assert.Null(row.FileRef);
        Assert.Equal("6A866FF3-0C79-49B4-B5E4-679FB59337CA", row.UniqueId);
    }

    [Fact]
    public void Parse_InvalidTokenMarker_SetsTokenInvalid()
    {
        var xml = """
        <GetListItemChangesSinceTokenResult xmlns:rs='urn:schemas-microsoft-com:rowset' xmlns:z='#RowsetSchema'>
          <listitems>
            <Changes LastChangeToken="">
              <Id ChangeType="InvalidToken">0</Id>
            </Changes>
          </listitems>
        </GetListItemChangesSinceTokenResult>
        """;

        var result = SharePointChangeXmlParser.Parse(xml);

        Assert.True(result.TokenInvalid);
        Assert.Empty(result.Rows);
    }

    [Fact]
    public void Parse_ArabicFilename_PreservedVerbatim()
    {
        var xml = """
        <GetListItemChangesSinceTokenResult xmlns:rs='urn:schemas-microsoft-com:rowset' xmlns:z='#RowsetSchema'>
          <listitems>
            <Changes LastChangeToken="tok-1">
              <Id ChangeType="Add" UniqueId="{11111111-1111-1111-1111-111111111111}">30</Id>
            </Changes>
            <rs:data ItemCount="1">
              <z:row ows_ID="30" ows_FSObjType="0" ows_FileLeafRef="30;#مستند تجريبي.docx" ows_FileRef="30;#Documents/مستند تجريبي.docx" />
            </rs:data>
          </listitems>
        </GetListItemChangesSinceTokenResult>
        """;

        var result = SharePointChangeXmlParser.Parse(xml);

        var row = Assert.Single(result.Rows);
        Assert.Equal("مستند تجريبي.docx", row.FileLeafRef);
        Assert.Equal("Documents/مستند تجريبي.docx", row.FileRef);
    }

    [Fact]
    public void Parse_UnicodeFilename_PreservedVerbatim()
    {
        var xml = """
        <GetListItemChangesSinceTokenResult xmlns:rs='urn:schemas-microsoft-com:rowset' xmlns:z='#RowsetSchema'>
          <listitems>
            <Changes LastChangeToken="tok-1">
              <Id ChangeType="Add" UniqueId="{22222222-2222-2222-2222-222222222222}">31</Id>
            </Changes>
            <rs:data ItemCount="1">
              <z:row ows_ID="31" ows_FSObjType="0" ows_FileLeafRef="31;#報告書_最終版.pdf" ows_FileRef="31;#Documents/報告書_最終版.pdf" />
            </rs:data>
          </listitems>
        </GetListItemChangesSinceTokenResult>
        """;

        var result = SharePointChangeXmlParser.Parse(xml);

        var row = Assert.Single(result.Rows);
        Assert.Equal("報告書_最終版.pdf", row.FileLeafRef);
    }

    [Fact]
    public void Parse_FolderRow_IsFlaggedAsFolder()
    {
        var xml = """
        <GetListItemChangesSinceTokenResult xmlns:rs='urn:schemas-microsoft-com:rowset' xmlns:z='#RowsetSchema'>
          <listitems>
            <Changes LastChangeToken="tok-1">
              <Id ChangeType="Add">40</Id>
            </Changes>
            <rs:data ItemCount="1">
              <z:row ows_ID="40" ows_FSObjType="1" ows_FileLeafRef="SubFolder" ows_FileRef="Documents/SubFolder" />
            </rs:data>
          </listitems>
        </GetListItemChangesSinceTokenResult>
        """;

        var result = SharePointChangeXmlParser.Parse(xml);

        Assert.True(Assert.Single(result.Rows).IsFolder);
    }

    [Fact]
    public void Parse_ContinuationPosition_IsExtracted()
    {
        var xml = """
        <GetListItemChangesSinceTokenResult xmlns:rs='urn:schemas-microsoft-com:rowset' xmlns:z='#RowsetSchema'>
          <listitems ListItemCollectionPositionNext="Paged=TRUE&amp;p_ID=50">
            <Changes LastChangeToken="tok-1" />
          </listitems>
        </GetListItemChangesSinceTokenResult>
        """;

        var result = SharePointChangeXmlParser.Parse(xml);

        Assert.Equal("Paged=TRUE&p_ID=50", result.ListItemCollectionPositionNext);
    }

    [Fact]
    public void Parse_BootstrapQueryWithNoChangesBlock_ClassifiesAllRowsAsAdd()
    {
        // A ChangeToken=null query returns every current item with no <Changes> block at all --
        // the "full snapshot" shape. Confirmed by documented SharePoint semantics (not separately
        // exercised live beyond the add/delete cases above); see docs/INCREMENTAL_CRAWL_DESIGN.md.
        var xml = """
        <GetListItemChangesSinceTokenResult xmlns:rs='urn:schemas-microsoft-com:rowset' xmlns:z='#RowsetSchema'>
          <listitems>
            <rs:data ItemCount="1">
              <z:row ows_ID="1" ows_FSObjType="0" ows_FileLeafRef="1;#A.pdf" ows_FileRef="1;#Documents/A.pdf" />
            </rs:data>
          </listitems>
        </GetListItemChangesSinceTokenResult>
        """;

        var result = SharePointChangeXmlParser.Parse(xml);

        var row = Assert.Single(result.Rows);
        Assert.Equal(SpChangeType.Add, row.ChangeType);
    }

    // Parser security: DTD/external-entity processing must be rejected outright rather than
    // silently resolved, so a malicious or compromised response can never be used for XXE.
    [Fact]
    public void Parse_DoctypeDeclaration_ThrowsMalformedResponse()
    {
        var xml = """
        <?xml version="1.0"?>
        <!DOCTYPE GetListItemChangesSinceTokenResult [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>
        <GetListItemChangesSinceTokenResult>
          <listitems><Changes LastChangeToken="&xxe;" /></listitems>
        </GetListItemChangesSinceTokenResult>
        """;

        var ex = Assert.Throws<SharePointChangeTrackingException>(() => SharePointChangeXmlParser.Parse(xml));
        Assert.Equal(SpChangeTrackingFailureKind.MalformedResponse, ex.FailureKind);
    }

    [Fact]
    public void Parse_NotWellFormedXml_ThrowsMalformedResponse()
    {
        var ex = Assert.Throws<SharePointChangeTrackingException>(() => SharePointChangeXmlParser.Parse("<unclosed>"));
        Assert.Equal(SpChangeTrackingFailureKind.MalformedResponse, ex.FailureKind);
    }

    [Fact]
    public void Parse_EmptyBody_ThrowsMalformedResponse()
    {
        var ex = Assert.Throws<SharePointChangeTrackingException>(() => SharePointChangeXmlParser.Parse(""));
        Assert.Equal(SpChangeTrackingFailureKind.MalformedResponse, ex.FailureKind);
    }

    [Theory]
    [InlineData("25;#Test Document for crawl.docx", "Test Document for crawl.docx")]
    [InlineData("0;#NoLookupPrefixNumberOnly", "NoLookupPrefixNumberOnly")]
    [InlineData("PlainValueWithoutSeparator", "PlainValueWithoutSeparator")]
    [InlineData("NotANumber;#value", "NotANumber;#value")]
    [InlineData(null, null)]
    public void StripLookupPrefix_HandlesExpectedShapes(string? input, string? expected)
    {
        Assert.Equal(expected, SharePointChangeXmlParser.StripLookupPrefix(input));
    }
}
