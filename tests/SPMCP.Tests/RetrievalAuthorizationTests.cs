using System.Net;
using Microsoft.Extensions.Logging.Abstractions;
using Microsoft.Extensions.Options;

namespace SPMCP.Tests;

// Phase 5 coverage for per-user SharePoint permission trimming on hybrid retrieval.
// DocumentIdentityResolver / RetrievalAuthorizationFilter are pure (no SharePoint/Qdrant
// dependency), consistent with the existing RetrievalService.SelectDiversePassages convention,
// so URL handling and filtering/backfill rules are unit-testable without mocks.
public class DocumentIdentityResolverTests
{
    [Fact]
    public void ServerRelativeUrl_NormalizesToDecodedPath()
    {
        var key = DocumentIdentityResolver.Normalize("/Shared Documents/Report.docx");
        Assert.Equal("/Shared Documents/Report.docx", key);
    }

    [Fact]
    public void AbsoluteUrl_NormalizesToPathOnly()
    {
        var key = DocumentIdentityResolver.Normalize("http://dsp.contoso.example/Shared Documents/Report.docx");
        Assert.Equal("/Shared Documents/Report.docx", key);
    }

    [Fact]
    public void EncodedSpaces_AndPlainSpaces_ResolveToSameKey()
    {
        var encoded = DocumentIdentityResolver.Normalize("/Shared%20Documents/Report.docx");
        var plain = DocumentIdentityResolver.Normalize("/Shared Documents/Report.docx");
        Assert.Equal(plain, encoded);
    }

    [Fact]
    public void TildeEncodedSpace_ResolvesToSameKeyAsPlainSpace()
    {
        // GetValidUrl elsewhere in this codebase substitutes "~" for spaces; the resolver must
        // fold that back in so both forms collapse to one document identity.
        var tilde = DocumentIdentityResolver.Normalize("/Shared~Documents/Report.docx");
        var plain = DocumentIdentityResolver.Normalize("/Shared Documents/Report.docx");
        Assert.Equal(plain, tilde);
    }

    [Fact]
    public void ArabicFilename_RoundTripsThroughEncodingUnchanged()
    {
        var decoded = "/Shared Documents/تقرير مالي.docx";
        var encoded = Uri.EscapeDataString(decoded).Replace("%2F", "/");
        var keyFromDecoded = DocumentIdentityResolver.Normalize(decoded);
        var keyFromEncoded = DocumentIdentityResolver.Normalize("/" + encoded.TrimStart('/'));
        Assert.Equal(decoded, keyFromDecoded);
        Assert.Equal(keyFromDecoded, keyFromEncoded);
    }

    [Fact]
    public void UnicodeFilename_IsPreservedVerbatim()
    {
        var key = DocumentIdentityResolver.Normalize("/Shared Documents/Café résumé.docx");
        Assert.Equal("/Shared Documents/Café résumé.docx", key);
    }

    [Fact]
    public void QueryStringAndFragment_AreStripped()
    {
        var key = DocumentIdentityResolver.Normalize("/Shared Documents/Report.docx?web=1#section2");
        Assert.Equal("/Shared Documents/Report.docx", key);
    }

    [Fact]
    public void TrailingSlash_IsNormalizedAway()
    {
        var key = DocumentIdentityResolver.Normalize("/Shared Documents/Report.docx/");
        Assert.Equal("/Shared Documents/Report.docx", key);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void NullOrEmpty_FailsClosed(string? input)
    {
        Assert.Null(DocumentIdentityResolver.Normalize(input));
    }

    [Fact]
    public void PathTraversal_FailsClosed()
    {
        Assert.Null(DocumentIdentityResolver.Normalize("/Shared Documents/../secured/Report.docx"));
    }

    [Fact]
    public void MalformedAbsoluteUrl_FailsClosed()
    {
        Assert.Null(DocumentIdentityResolver.Normalize("http://"));
    }
}

public class RetrievalAuthorizationFilterTests
{
    private static SpFileInfo Doc(string title, string path) => new(title, path, path);

    [Fact]
    public void GroupDistinctDocuments_DedupesMultipleChunksOfSameFile()
    {
        var candidates = new List<SpFileInfo>
        {
            Doc("A.docx", "/A.docx"),
            Doc("A.docx", "/A.docx"),
            Doc("B.docx", "/B.docx"),
        };

        var groups = RetrievalAuthorizationFilter.GroupDistinctDocuments(candidates);

        Assert.Equal(2, groups.Count);
    }

    [Fact]
    public void GroupDistinctDocuments_DedupesEncodedAndDecodedDuplicateReferences()
    {
        var candidates = new List<SpFileInfo>
        {
            Doc("Report.docx", "/Shared Documents/Report.docx"),
            Doc("Report.docx", "/Shared%20Documents/Report.docx"),
        };

        var groups = RetrievalAuthorizationFilter.GroupDistinctDocuments(candidates);

        Assert.Single(groups);
    }

    [Fact]
    public void GroupDistinctDocuments_IsCaseInsensitive()
    {
        var candidates = new List<SpFileInfo>
        {
            Doc("Report.docx", "/Shared Documents/Report.docx"),
            Doc("Report.docx", "/SHARED DOCUMENTS/REPORT.DOCX"),
        };

        var groups = RetrievalAuthorizationFilter.GroupDistinctDocuments(candidates);

        Assert.Single(groups);
    }

    [Fact]
    public void GroupDistinctDocuments_ExcludesUnresolvableCandidates()
    {
        var candidates = new List<SpFileInfo>
        {
            Doc("Bad", "/../escape.docx"),
            Doc("Good", "/Good.docx"),
        };

        var groups = RetrievalAuthorizationFilter.GroupDistinctDocuments(candidates);

        Assert.Single(groups);
        Assert.Equal("/Good.docx", groups.Values.Single().ServerRelativeUrl);
    }

    [Fact]
    public void Apply_KeepsOnlyAuthorizedDocuments()
    {
        var candidates = new List<SpFileInfo>
        {
            Doc("Omega", "/Project Omega.docx"),
            Doc("Contract", "/Contract.docx"),
        };
        var decisions = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase)
        {
            ["/Project Omega.docx"] = false,
            ["/Contract.docx"] = true,
        };

        var kept = RetrievalAuthorizationFilter.Apply(candidates, decisions);

        Assert.Single(kept);
        Assert.Equal("/Contract.docx", kept[0].ServerRelativeUrl);
    }

    [Fact]
    public void Apply_ExcludesCandidatesWithNoDecisionRecorded()
    {
        // A document that was never checked (e.g. dropped during grouping) must never be
        // treated as authorized by default.
        var candidates = new List<SpFileInfo> { Doc("Unknown", "/Unknown.docx") };
        var decisions = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);

        var kept = RetrievalAuthorizationFilter.Apply(candidates, decisions);

        Assert.Empty(kept);
    }

    [Fact]
    public void Apply_DoesNotBackfillWithUnauthorizedContent_WhenFewerAuthorizedThanRequested()
    {
        var candidates = Enumerable.Range(0, 5).Select(i => Doc($"F{i}", $"/F{i}.docx")).ToList();
        var decisions = candidates.ToDictionary(
            c => c.ServerRelativeUrl,
            c => c.ServerRelativeUrl == "/F0.docx",
            StringComparer.OrdinalIgnoreCase);

        var kept = RetrievalAuthorizationFilter.Apply(candidates, decisions);

        Assert.Single(kept); // only the one authorized document, never padded with the other 4
    }

    [Fact]
    public void Apply_MultipleChunksOfAuthorizedDocument_AllKept()
    {
        var candidates = new List<SpFileInfo>
        {
            Doc("Omega", "/Project Omega.docx"),
            Doc("Omega", "/Project Omega.docx"),
            Doc("Omega", "/Project Omega.docx"),
        };
        var decisions = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase) { ["/Project Omega.docx"] = true };

        var kept = RetrievalAuthorizationFilter.Apply(candidates, decisions);

        Assert.Equal(3, kept.Count);
    }
}

// Verifies SharePointService.UserCanReadAsync's masked-site overload against a fake HTTP
// handler: it must query whichever site base URL is passed in (the masked site for retrieval
// candidates), never silently substitute SecureSiteUrl, and must fail closed on HTTP errors,
// timeouts, and malformed/unrecognized responses.
public class SharePointServiceUserCanReadAsyncSiteOverloadTests
{
    private sealed class FakeHandler : HttpMessageHandler
    {
        public string? LastRequestedUri;
        public Func<HttpRequestMessage, HttpResponseMessage> Respond;
        public FakeHandler(Func<HttpRequestMessage, HttpResponseMessage> respond) => Respond = respond;

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            LastRequestedUri = request.RequestUri?.ToString();
            return Task.FromResult(Respond(request));
        }
    }

    // SPMCP.Indexer also declares a global-namespace "SharePointOptions" class (it has no
    // namespace of its own), making the simple name ambiguous across the two project references
    // in this test assembly. Resolve the Server's version by reflecting off an unambiguous
    // Server type instead of naming "SharePointOptions" directly, and hand the instance to the
    // SharePointService constructor via `dynamic` so the compiler never needs the static type.
    private static dynamic MakeServerSharePointOptions(string siteUrl, string secureSiteUrl)
    {
        var optionsType = typeof(SharePointService).Assembly.GetType("SharePointOptions")!;
        var instance = Activator.CreateInstance(optionsType)!;
        optionsType.GetProperty("SiteUrl")!.SetValue(instance, siteUrl);
        optionsType.GetProperty("SecureSiteUrl")!.SetValue(instance, secureSiteUrl);
        var create = typeof(Options).GetMethod(nameof(Options.Create))!.MakeGenericMethod(optionsType);
        return create.Invoke(null, new[] { instance })!;
    }

    private static (SharePointService svc, FakeHandler handler) Make(Func<HttpRequestMessage, HttpResponseMessage> respond)
    {
        var handler = new FakeHandler(respond);
        var http = new HttpClient(handler) { BaseAddress = new Uri("http://masked.example/") };
        var client = new SharePointClient(http);
        dynamic opt = MakeServerSharePointOptions("http://masked.example", "http://masked.example/sites/secured");
        var svc = new SharePointService(client, NullLogger<SharePointService>.Instance, opt);
        return (svc, handler);
    }

    private static HttpResponseMessage JsonOk(string low) => new(HttpStatusCode.OK)
    {
        Content = new StringContent($"{{\"d\":{{\"GetUserEffectivePermissions\":{{\"Low\":\"{low}\"}}}}}}",
            System.Text.Encoding.UTF8, "application/json")
    };

    [Fact]
    public async Task AllowedPermission_OnExplicitSite_ReturnsTrue_AndQueriesThatSite()
    {
        var (svc, handler) = Make(_ => JsonOk("1"));

        var result = await svc.UserCanReadAsync("/Project Omega.docx", "i:0#.w|CONTOSO\\shawa", "http://masked.example/different-library", default);

        Assert.True(result);
        Assert.StartsWith("http://masked.example/different-library", handler.LastRequestedUri);
    }

    [Fact]
    public async Task DeniedPermission_ReturnsFalse()
    {
        var (svc, _) = Make(_ => JsonOk("0"));

        var result = await svc.UserCanReadAsync("/Project Omega.docx", "i:0#.w|CONTOSO\\testb", "http://masked.example", default);

        Assert.False(result);
    }

    [Fact]
    public async Task HttpError_FailsClosed()
    {
        var (svc, _) = Make(_ => new HttpResponseMessage(HttpStatusCode.InternalServerError));

        var result = await svc.UserCanReadAsync("/Project Omega.docx", "i:0#.w|CONTOSO\\shawa", "http://masked.example", default);

        Assert.False(result);
    }

    [Fact]
    public async Task MissingDocument_404_FailsClosed()
    {
        var (svc, _) = Make(_ => new HttpResponseMessage(HttpStatusCode.NotFound));

        var result = await svc.UserCanReadAsync("/Missing.docx", "i:0#.w|CONTOSO\\shawa", "http://masked.example", default);

        Assert.False(result);
    }

    [Fact]
    public async Task UnrecognizedResponseShape_FailsClosed()
    {
        var (svc, _) = Make(_ => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent("{\"unexpected\":true}", System.Text.Encoding.UTF8, "application/json")
        });

        var result = await svc.UserCanReadAsync("/Project Omega.docx", "i:0#.w|CONTOSO\\shawa", "http://masked.example", default);

        Assert.False(result);
    }

    [Fact]
    public async Task Timeout_FailsClosed()
    {
        var handler = new FakeHandler(_ => throw new TaskCanceledException("simulated timeout"));
        var http = new HttpClient(handler) { BaseAddress = new Uri("http://masked.example/") };
        dynamic opt = MakeServerSharePointOptions("http://masked.example", "http://masked.example/sites/secured");
        var svc = new SharePointService(new SharePointClient(http), NullLogger<SharePointService>.Instance, opt);

        var result = await svc.UserCanReadAsync("/Project Omega.docx", "i:0#.w|CONTOSO\\shawa", "http://masked.example", default);

        Assert.False(result);
    }

    [Fact]
    public async Task LegacyThreeArgOverload_StillQueriesSecureSite_Unchanged()
    {
        // sp_reveal_original relies on this exact overload continuing to check the secure site;
        // this is a regression guard that the new masked-site overload didn't change it.
        var (svc, handler) = Make(_ => JsonOk("1"));

        var result = await svc.UserCanReadAsync("/Project Omega.docx", "i:0#.w|CONTOSO\\shawa", default);

        Assert.True(result);
        Assert.StartsWith("http://masked.example/sites/secured", handler.LastRequestedUri);
    }
}
