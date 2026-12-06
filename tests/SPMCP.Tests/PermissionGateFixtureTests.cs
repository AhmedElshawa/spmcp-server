using System.Text.Json;

namespace SPMCP.Tests;

// Stage 9: verifies the GetUserEffectivePermissions REST shape against a captured lab response
// (odata=verbose), and that UserCanReadAsync's URL construction leaves the file path un-encoded.
public class PermissionGateFixtureTests
{
    private static string FixturePath(string fileName) =>
        Path.Combine(AppContext.BaseDirectory, "Fixtures", fileName);

    // (a) The same lookup used by UserCanReadAsync (d.GetUserEffectivePermissions.Low, falling back to
    // GetUserEffectivePermissions.Low) finds Low in the captured verbose fixture, and the parser accepts it.
    [Fact]
    public void VerboseFixture_Low4294967295_LookupFindsLow_AndParserReturnsTrue()
    {
        using var doc = JsonDocument.Parse(File.ReadAllText(FixturePath("GetUserEffectivePermissions.verbose.json")));

        var found = JsonHelpers.TryPath(doc.RootElement, "d.GetUserEffectivePermissions.Low", out var lowEl)
                    || JsonHelpers.TryPath(doc.RootElement, "GetUserEffectivePermissions.Low", out lowEl);
        Assert.True(found);

        var low = lowEl.ValueKind == JsonValueKind.String ? lowEl.GetString() : lowEl.ToString();
        Assert.Equal("4294967295", low);
        Assert.True(BasePermissionsParser.CanViewListItems(low));
    }

    // (b) A copy with Low "4294967294" (bit 0 clear) is found but the parser returns false.
    [Fact]
    public void VerboseFixture_Low4294967294_LookupFindsLow_AndParserReturnsFalse()
    {
        using var doc = JsonDocument.Parse(File.ReadAllText(FixturePath("GetUserEffectivePermissions.verbose.no-view.json")));

        var found = JsonHelpers.TryPath(doc.RootElement, "d.GetUserEffectivePermissions.Low", out var lowEl)
                    || JsonHelpers.TryPath(doc.RootElement, "GetUserEffectivePermissions.Low", out lowEl);
        Assert.True(found);

        var low = lowEl.ValueKind == JsonValueKind.String ? lowEl.GetString() : lowEl.ToString();
        Assert.Equal("4294967294", low);
        Assert.False(BasePermissionsParser.CanViewListItems(low));
    }

    // (c) URL-building: the file path must be inserted raw (SharePoint-literal-escaped, not URL-encoded)
    // inside the OData literal, so spaces survive verbatim and a literal "'" is doubled.
    [Fact]
    public void BuildUserEffectivePermissionsUrl_PathIsLiteralEscapedNotUrlEncoded()
    {
        var url = SharePointService.BuildUserEffectivePermissionsUrl(
            secureSiteUrl: "https://contoso.sharepoint.com/sites/secured",
            fileServerRelativeUrl: "/sites/secured/Shared Documents/It's a test.docx",
            spLoginName: "i:0#.w|CONTOSO\\ahmed");

        Assert.Contains(
            "GetFileByServerRelativeUrl('/sites/secured/Shared Documents/It''s a test.docx')",
            url);
        Assert.DoesNotContain("%20", url);
    }
}
