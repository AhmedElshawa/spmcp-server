using System.Net;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Extensions.Caching.Memory;
using Microsoft.Extensions.Logging.Abstractions;
using Microsoft.Extensions.Options;

namespace SPMCP.Tests;

// Closes the sp_download authorization gap identified in docs/RETRIEVAL_SECURITY_REVIEW.md:
// sp_download previously returned raw document content for any caller-supplied path with no
// SharePoint permission check at all. SharePointLocationGuard is pure (no SharePoint/HTTP
// dependency), consistent with DocumentIdentityResolver/RetrievalAuthorizationFilter, so path
// confinement and traversal/host rejection are unit-testable without mocks. The remaining
// authorization-flow tests exercise SharePointTools.DownloadAsync end-to-end against a fake HTTP
// handler, the same pattern used by SharePointServiceUserCanReadAsyncSiteOverloadTests.
public class SharePointLocationGuardTests
{
    private const string Masked = "http://masked.example";
    private const string Secure = "http://masked.example/sites/secured";

    [Fact]
    public void ServerRelativePathUnderMaskedSite_Resolves()
    {
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/Shared Documents/Report.docx", Masked, Secure, out var path);

        Assert.True(ok);
        Assert.Equal("/Shared Documents/Report.docx", path);
    }

    [Fact]
    public void AbsoluteUrlOnMaskedHost_Resolves()
    {
        var ok = SharePointLocationGuard.TryResolveMaskedPath($"{Masked}/Shared Documents/Report.docx", Masked, Secure, out var path);

        Assert.True(ok);
        Assert.Equal("/Shared Documents/Report.docx", path);
    }

    [Fact]
    public void EncodedSpaces_ResolveToDecodedPath()
    {
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/Shared%20Documents/Report.docx", Masked, Secure, out var path);

        Assert.True(ok);
        Assert.Equal("/Shared Documents/Report.docx", path);
    }

    [Fact]
    public void ArabicFilename_Resolves()
    {
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/Shared Documents/تقرير مالي.docx", Masked, Secure, out var path);

        Assert.True(ok);
        Assert.Equal("/Shared Documents/تقرير مالي.docx", path);
    }

    [Fact]
    public void PathTraversal_FailsClosed()
    {
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/Shared Documents/../secured/Report.docx", Masked, Secure, out var path);

        Assert.False(ok);
        Assert.Null(path);
    }

    [Fact]
    public void PathUnderSecuredOriginalLibrary_IsRejected()
    {
        // The security boundary this task exists to close: a path that resolves under the
        // secured-original site's own prefix must never be downloadable directly, even though it
        // is otherwise a well-formed, non-traversal path on the same host.
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/sites/secured/Project Omega.docx", Masked, Secure, out var path);

        Assert.False(ok);
        Assert.Null(path);
    }

    [Fact]
    public void AbsoluteUrlOnSecuredOriginalHost_IsRejected()
    {
        var ok = SharePointLocationGuard.TryResolveMaskedPath($"{Secure}/Project Omega.docx", Masked, Secure, out var path);

        Assert.False(ok);
        Assert.Null(path);
    }

    [Fact]
    public void AbsoluteUrlOnUnrelatedHost_IsRejected()
    {
        var ok = SharePointLocationGuard.TryResolveMaskedPath("http://attacker.example/Shared Documents/Report.docx", Masked, Secure, out var path);

        Assert.False(ok);
        Assert.Null(path);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    public void NullOrEmptyPath_FailsClosed(string? input)
    {
        var ok = SharePointLocationGuard.TryResolveMaskedPath(input, Masked, Secure, out var path);

        Assert.False(ok);
        Assert.Null(path);
    }

    [Fact]
    public void WhenSecureSiteHasNoDistinctPrefix_EntireSharedHostFailsClosed()
    {
        // A misconfiguration where the "secure" site is the host root itself must not be treated
        // as "no secure sub-path to avoid" -- fail closed rather than silently allowing everything.
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/Shared Documents/Report.docx", Masked, Masked, out var path);

        Assert.False(ok);
        Assert.Null(path);
    }

    [Fact]
    public void DoubleEncodedPath_FailsClosed()
    {
        // "%2520" is "%20" (an encoded space) encoded a second time. A single decode pass yields
        // the literal, still-encoded text "%20Documents" rather than a real space -- residual
        // "%XX" after one unescape is rejected outright instead of being decoded again.
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/Shared%2520Documents/Report.docx", Masked, Secure, out var path);

        Assert.False(ok);
        Assert.Null(path);
    }

    [Fact]
    public void DoubleEncodedDotSegmentTraversal_FailsClosed()
    {
        // "%252e%252e" is ".." encoded twice. One decode pass yields the literal text "%2e%2e" --
        // not yet "..", so the raw/decoded ".." checks alone would miss it. Only decoding a SECOND
        // time (which this fix refuses to do) would turn it into an actual traversal segment that
        // could escape the masked site's confinement. The residual-percent-encoding check must
        // catch this before any second decode ever happens.
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/Shared Documents/%252e%252e/sites/secured/Project Omega.docx", Masked, Secure, out var path);

        Assert.False(ok);
        Assert.Null(path);
    }

    [Fact]
    public void DoubleEncodedReservedCharacter_FailsClosed()
    {
        // "%252B" is "+" ('%2B') encoded a second time. .NET's Uri parser only auto-decodes
        // percent-encoded *unreserved* characters (letters/digits/-/./_/~) during parsing, so a
        // reserved character like '+' stays encoded through that stage; one explicit decode pass
        // then yields the still-encoded literal text "%2B" -- residual percent-encoding -> reject.
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/Shared Documents/File%252BB.docx", Masked, Secure, out var path);

        Assert.False(ok);
        Assert.Null(path);
    }

    [Fact]
    public void EncodedSeparator_DecodesConsistentlyInOnePass()
    {
        // "%2F" is an encoded "/". A single decode pass turns it into a real separator
        // deterministically -- the same value is used for both the permission check and the
        // eventual download request, so this does not create a divergence, even though it changes
        // the apparent segment structure of the raw input.
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/Shared Documents%2FReport.docx", Masked, Secure, out var path);

        Assert.True(ok);
        Assert.Equal("/Shared Documents/Report.docx", path);
    }

    [Fact]
    public void UnicodeFilename_Resolves()
    {
        var ok = SharePointLocationGuard.TryResolveMaskedPath("/Shared Documents/Café Résumé.docx", Masked, Secure, out var path);

        Assert.True(ok);
        Assert.Equal("/Shared Documents/Café Résumé.docx", path);
    }

    [Fact]
    public void EncodedAndDecodedEquivalentPaths_ResolveToSameIdentity()
    {
        var okEncoded = SharePointLocationGuard.TryResolveMaskedPath("/Shared%20Documents/Report.docx", Masked, Secure, out var pathEncoded);
        var okDecoded = SharePointLocationGuard.TryResolveMaskedPath("/Shared Documents/Report.docx", Masked, Secure, out var pathDecoded);

        Assert.True(okEncoded);
        Assert.True(okDecoded);
        Assert.Equal(pathDecoded, pathEncoded);
    }
}

public class SharePointDownloadAuthorizationTests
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

    private sealed class FakeCallerContextProvider : ICallerContextProvider
    {
        private readonly CallerContext? _caller;
        public FakeCallerContextProvider(CallerContext? caller) => _caller = caller;
        public CallerContext GetRequired() => _caller ?? throw new UnauthorizedAccessException("no caller");
    }

    private sealed class FakeLoginNameMapper : ILoginNameMapper
    {
        private readonly string? _login;
        public FakeLoginNameMapper(string? login) => _login = login;
        public string? MapUpnToLogin(string? upn) => _login;
    }

    // SPMCP.Indexer also declares a global-namespace "SharePointOptions" class (it has no
    // namespace of its own), making the simple name ambiguous across the two project references
    // in this test assembly -- same ambiguity worked around in RetrievalAuthorizationTests.
    private static dynamic MakeServerSharePointOptions(string siteUrl, string secureSiteUrl)
    {
        var optionsType = typeof(SharePointService).Assembly.GetType("SharePointOptions")!;
        var instance = Activator.CreateInstance(optionsType)!;
        optionsType.GetProperty("SiteUrl")!.SetValue(instance, siteUrl);
        optionsType.GetProperty("SecureSiteUrl")!.SetValue(instance, secureSiteUrl);
        var create = typeof(Options).GetMethod(nameof(Options.Create))!.MakeGenericMethod(optionsType);
        return create.Invoke(null, new[] { instance })!;
    }

    private static HttpResponseMessage JsonOk(string low) => new(HttpStatusCode.OK)
    {
        Content = new StringContent($"{{\"d\":{{\"GetUserEffectivePermissions\":{{\"Low\":\"{low}\"}}}}}}",
            System.Text.Encoding.UTF8, "application/json")
    };

    // DownloadAsync always appends a ".docx" suffix before resolving the path, so
    // DownloadTextAsync always routes through FileTextExtractor's ExtractDocx (OpenXml) path --
    // plain text bytes would fail to parse as a docx and mask whether authorization itself
    // succeeded. Build real minimal docx bytes so content assertions reflect only the
    // authorization outcome, not an unrelated extraction failure.
    private static byte[] BuildDocxBytes(string text)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            mainPart.Document = new Document(new Body(new Paragraph(new Run(new Text(text)))));
            mainPart.Document.Save();
        }
        return ms.ToArray();
    }

    private static HttpResponseMessage DocxFileOk(string text) => new(HttpStatusCode.OK)
    {
        Content = new ByteArrayContent(BuildDocxBytes(text))
    };

    // SharePointOptions is also ambiguous for SharePointTools' constructor argument (same reason
    // as MakeServerSharePointOptions above), so the options instance and the constructed
    // SharePointTools are both kept dynamic to defer binding to runtime.
    private static (dynamic tools, FakeHandler handler) MakeTools(
        Func<HttpRequestMessage, HttpResponseMessage> respond,
        CallerContext? caller,
        string? spLogin,
        string maskedSite = "http://masked.example",
        string secureSite = "http://masked.example/sites/secured")
    {
        var handler = new FakeHandler(respond);
        var http = new HttpClient(handler) { BaseAddress = new Uri(maskedSite + "/") };
        var client = new SharePointClient(http);
        dynamic serverOpt = MakeServerSharePointOptions(maskedSite, secureSite);
        var sp = new SharePointService(client, NullLogger<SharePointService>.Instance, serverOpt);

        IOptions<SpmcpServerOptions> spmcpOpt = Options.Create(new SpmcpServerOptions
        {
            PublicUrl = "https://bot.example",
            MaskedSiteUrl = maskedSite,
            SecureSiteUrl = secureSite,
            QdrantHost = "localhost",
            QdrantPort = 6334,
            QdrantCollection = "docs",
            EmbeddingDimension = 384,
        });

        var secureLink = new SecureLinkService(new MemoryCache(new MemoryCacheOptions()));
        var callerProvider = new FakeCallerContextProvider(caller);
        var loginMapper = new FakeLoginNameMapper(spLogin);

        // DownloadAsync never touches RetrievalService; it is not exercised by these tests.
        dynamic tools = new SharePointTools(null!, sp, secureLink, serverOpt, spmcpOpt, NullLogger<SharePointTools>.Instance, callerProvider, loginMapper);
        return (tools, handler);
    }

    private static readonly CallerContext Shawa = new("oid-shawa", "shawa@contoso.example", "Shawa");

    // DownloadAsync's return type is an anonymous object, which the C# compiler emits as
    // implicitly internal -- dynamic member access on it fails across the assembly boundary
    // (RuntimeBinderException). Reflection sidesteps that: it reads the public auto-properties
    // directly rather than going through the dynamic-dispatch accessibility check.
    private static bool GetOk(object result) => (bool)result.GetType().GetProperty("ok")!.GetValue(result)!;
    private static string? GetString(object result, string name) => (string?)result.GetType().GetProperty(name)?.GetValue(result);

    [Fact]
    public async Task AuthorizedMaskedDocument_DownloadSucceeds()
    {
        var calls = 0;
        var (tools, handler) = MakeTools(req =>
        {
            calls++;
            return req.RequestUri!.ToString().Contains("GetUserEffectivePermissions")
                ? JsonOk("1")
                : DocxFileOk("policy body text");
        }, Shawa, "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync("Policy.docx", default(CancellationToken));

        Assert.True(GetOk(result));
        Assert.Contains("policy body text", GetString(result, "content"));
    }

    [Fact]
    public async Task UnauthorizedMaskedDocument_DownloadFails()
    {
        var (tools, _) = MakeTools(_ => JsonOk("0"), Shawa, "i:0#.w|CONTOSO\\testb");

        object result = await tools.DownloadAsync("Project Omega.docx", default(CancellationToken));

        Assert.False(GetOk(result));
        Assert.Equal("Access denied.", GetString(result, "error"));
    }

    [Fact]
    public async Task MissingCallerIdentity_FailsClosed()
    {
        var (tools, handler) = MakeTools(_ => JsonOk("1"), caller: null, spLogin: "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync("Policy.docx", default(CancellationToken));

        Assert.False(GetOk(result));
        Assert.Equal("Access denied.", GetString(result, "error"));
        Assert.Null(handler.LastRequestedUri); // no SharePoint call was ever made
    }

    [Fact]
    public async Task UnmappedUser_FailsClosed()
    {
        var (tools, handler) = MakeTools(_ => JsonOk("1"), Shawa, spLogin: null);

        object result = await tools.DownloadAsync("Policy.docx", default(CancellationToken));

        Assert.False(GetOk(result));
        Assert.Equal("Access denied.", GetString(result, "error"));
        Assert.Null(handler.LastRequestedUri);
    }

    [Fact]
    public async Task SharePointPermissionApiFailure_FailsClosed()
    {
        var (tools, _) = MakeTools(_ => new HttpResponseMessage(HttpStatusCode.InternalServerError), Shawa, "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync("Policy.docx", default(CancellationToken));

        Assert.False(GetOk(result));
        Assert.Equal("Access denied.", GetString(result, "error"));
    }

    [Fact]
    public async Task PermissionCheckTimeout_FailsClosed()
    {
        var (tools, _) = MakeTools(_ => throw new TaskCanceledException("simulated timeout"), Shawa, "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync("Policy.docx", default(CancellationToken));

        Assert.False(GetOk(result));
        Assert.Equal("Access denied.", GetString(result, "error"));
    }

    [Fact]
    public async Task EncodedSpacesAndArabicFilename_ResolveAndAuthorizeCorrectly()
    {
        var (tools, handler) = MakeTools(req =>
            req.RequestUri!.ToString().Contains("GetUserEffectivePermissions") ? JsonOk("1") : DocxFileOk("تقرير مالي content"),
            Shawa, "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync("/Shared%20Documents/تقرير مالي.docx", default(CancellationToken));

        Assert.True(GetOk(result));
    }

    [Fact]
    public async Task PathTraversal_IsRejectedBeforeAnySharePointCall()
    {
        var (tools, handler) = MakeTools(_ => JsonOk("1"), Shawa, "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync("/Shared Documents/../../secured/Report.docx", default(CancellationToken));

        Assert.False(GetOk(result));
        Assert.Equal("Access denied.", GetString(result, "error"));
        Assert.Null(handler.LastRequestedUri);
    }

    [Fact]
    public async Task CrossSiteAbsoluteUrl_IsRejectedBeforeAnySharePointCall()
    {
        var (tools, handler) = MakeTools(_ => JsonOk("1"), Shawa, "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync("http://attacker.example/Shared Documents/Report.docx", default(CancellationToken));

        Assert.False(GetOk(result));
        Assert.Equal("Access denied.", GetString(result, "error"));
        Assert.Null(handler.LastRequestedUri);
    }

    [Fact]
    public async Task SecuredOriginalLibraryPath_CannotBeDownloadedDirectly()
    {
        // Even if the caller is fully authorized and the permission API would say "yes", a path
        // under the secured-original site must be rejected before any permission check runs --
        // sp_reveal_original is the only sanctioned route to that content.
        var (tools, handler) = MakeTools(_ => JsonOk("1"), Shawa, "i:0#.w|CONTOSO\\shawa",
            maskedSite: "http://masked.example", secureSite: "http://masked.example/sites/secured");

        object result = await tools.DownloadAsync("http://masked.example/sites/secured/Project Omega.docx", default(CancellationToken));

        Assert.False(GetOk(result));
        Assert.Equal("Access denied.", GetString(result, "error"));
        Assert.Null(handler.LastRequestedUri);
    }

    [Theory]
    [InlineData("Report.pdf")]
    [InlineData("Report.xlsx")]
    [InlineData("Report.pptx")]
    [InlineData("Report.docx")]
    public async Task ExplicitSupportedExtension_IsNotMisSuffixed(string fileName)
    {
        // Regression for the ".docx" mis-suffixing bug: previously ANY path not literally ending
        // in ".docx" got ".docx" appended, turning "Report.pdf" into "Report.pdf.docx". The
        // extension-aware fix must leave an already-supported extension untouched.
        var (tools, handler) = MakeTools(req =>
            req.RequestUri!.ToString().Contains("GetUserEffectivePermissions")
                ? JsonOk("1")
                : new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(new byte[] { 1, 2, 3 }) },
            Shawa, "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync(fileName, default(CancellationToken));

        Assert.True(GetOk(result));
        Assert.Equal(fileName, GetString(result, "file_name"));
        Assert.Contains(Uri.EscapeDataString(fileName) + "')", handler.LastRequestedUri ?? "");
    }

    [Fact]
    public async Task BareFilenameWithNoExtension_StillDefaultsToDocx()
    {
        // The original convenience behavior (a filename with no extension at all defaults to
        // ".docx") must be preserved -- only genuinely ambiguous "no extension" input gets the
        // default appended, not every non-".docx" path.
        var (tools, _) = MakeTools(req =>
            req.RequestUri!.ToString().Contains("GetUserEffectivePermissions") ? JsonOk("1") : DocxFileOk("body"),
            Shawa, "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync("PolicyDoc", default(CancellationToken));

        Assert.True(GetOk(result));
        Assert.Equal("PolicyDoc.docx", GetString(result, "file_name"));
    }

    [Fact]
    public async Task PermissionCheckAndDownload_UseTheExactSameCanonicalPath()
    {
        // The core canonicalization guarantee: the path segment-escaped into the download request
        // must decode back to exactly the path that was permission-checked -- no second, divergent
        // decode pass. Encoded spaces + an Arabic filename exercise non-trivial escaping.
        string? permissionCheckedPath = null;
        string? downloadRequestedPath = null;
        var (tools, _) = MakeTools(req =>
        {
            var uri = req.RequestUri!.ToString();
            if (uri.Contains("GetUserEffectivePermissions"))
            {
                // BuildUserEffectivePermissionsUrl embeds the literal (not re-escaped) canonical
                // path directly between the quotes; HttpClient percent-encodes it for transport,
                // so decode it back for comparison against the download request below.
                permissionCheckedPath = Uri.UnescapeDataString(
                    System.Text.RegularExpressions.Regex.Match(uri, @"GetFileByServerRelativeUrl\('(.+?)'\)/ListItemAllFields").Groups[1].Value);
                return JsonOk("1");
            }
            downloadRequestedPath = Uri.UnescapeDataString(
                System.Text.RegularExpressions.Regex.Match(uri, @"GetFileByServerRelativeUrl\('(.+?)'\)/\$value").Groups[1].Value);
            return DocxFileOk("body");
        }, Shawa, "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync("/Shared%20Documents/تقرير مالي.docx", default(CancellationToken));

        Assert.True(GetOk(result));
        Assert.Equal(permissionCheckedPath, downloadRequestedPath);
    }

    [Fact]
    public async Task DoubleEncodedTraversalPath_FailsClosedBeforeAnySharePointCall()
    {
        var (tools, handler) = MakeTools(_ => JsonOk("1"), Shawa, "i:0#.w|CONTOSO\\shawa");

        object result = await tools.DownloadAsync("/Shared Documents/%252e%252e/sites/secured/Project Omega.docx", default(CancellationToken));

        Assert.False(GetOk(result));
        Assert.Equal("Access denied.", GetString(result, "error"));
        Assert.Null(handler.LastRequestedUri);
    }
}
