using System.Net;
using System.Text;
using Microsoft.Extensions.Logging.Abstractions;
// Plain "SharePointClient" resolves to the global-namespace server-side class first (global
// namespace is searched before usings), so this alias is required to unambiguously reach the
// indexer's namespaced SPMCP.Indexer.SharePointClient under test here.
using IndexerSharePointClient = SPMCP.Indexer.SharePointClient;

namespace SPMCP.Tests;

// Defect: the indexer's GetListItemChangesSinceToken call returned HTTP 400, while a manually
// constructed request against the same live SharePoint environment returned HTTP 200. The
// manually verified request body is exactly:
//   {"query":{"__metadata":{"type":"SP.ChangeLogItemQuery"},"ChangeToken":<token-or-null>,
//    "Query":"","QueryOptions":"TRUE"}}
// (QueryOptions as the literal string "TRUE", not XML, and an explicit empty "Query" the previous
// body omitted entirely). BuildChangesSinceTokenRequestBody is the pure body-construction helper
// extracted from IndexerSharePointClient.GetListItemChangesSinceTokenRawAsync so this exact shape can be
// asserted directly; GetListItemChangesSinceTokenRawAsync_SendsExpectedHeadersAndBody below drives
// the method end-to-end through a fake HttpMessageHandler to also confirm the three required
// headers (Accept, Content-Type, X-RequestDigest) reach the actual HTTP request.
public class GetListItemChangesSinceTokenRequestTests
{
    [Fact]
    public void BuildChangesSinceTokenRequestBody_NullToken_MatchesVerifiedLiveRequestBody()
    {
        var expected = "{\"query\":{\"__metadata\":{\"type\":\"SP.ChangeLogItemQuery\"},\"ChangeToken\":null,\"Query\":\"\",\"QueryOptions\":\"TRUE\"}}";

        var actual = IndexerSharePointClient.BuildChangesSinceTokenRequestBody(null);

        Assert.Equal(expected, actual);
    }

    [Fact]
    public void BuildChangesSinceTokenRequestBody_WithToken_MatchesVerifiedLiveRequestBody()
    {
        var expected = "{\"query\":{\"__metadata\":{\"type\":\"SP.ChangeLogItemQuery\"},\"ChangeToken\":\"1;3;8e441157-8bd4-41bd-b9b3-1e57f5688acd;638700000000000000;123\",\"Query\":\"\",\"QueryOptions\":\"TRUE\"}}";

        var actual = IndexerSharePointClient.BuildChangesSinceTokenRequestBody("1;3;8e441157-8bd4-41bd-b9b3-1e57f5688acd;638700000000000000;123");

        Assert.Equal(expected, actual);
    }

    [Fact]
    public async Task GetListItemChangesSinceTokenRawAsync_SendsExpectedHeadersAndBody()
    {
        HttpRequestMessage? captured = null;
        string? capturedBody = null;

        var handler = new FakeHandler(request =>
        {
            if (request.RequestUri!.AbsolutePath.EndsWith("contextinfo"))
            {
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = new StringContent("""{"d":{"GetContextWebInformation":{"FormDigestValue":"test-digest-value"}}}""", Encoding.UTF8, "application/json")
                };
            }

            captured = request;
            capturedBody = request.Content?.ReadAsStringAsync().GetAwaiter().GetResult();
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent("<GetListItemChangesSinceTokenResult></GetListItemChangesSinceTokenResult>", Encoding.UTF8, "text/xml")
            };
        });

        var http = new HttpClient(handler) { BaseAddress = new Uri("http://masked.example/") };
        var client = new IndexerSharePointClient(http, NullLogger<IndexerSharePointClient>.Instance);

        await client.GetListItemChangesSinceTokenRawAsync("8e441157-8bd4-41bd-b9b3-1e57f5688acd", null, null, CancellationToken.None);

        Assert.NotNull(captured);
        Assert.True(captured!.Headers.TryGetValues("Accept", out var acceptValues));
        Assert.Contains(acceptValues!, v => v.Contains("xml"));
        // HttpClient always serializes a MediaTypeHeaderValue via its own ToString(), which inserts
        // a space after ';' ("application/json; odata=verbose") regardless of how the literal
        // string was parsed; this is unavoidable through the public HttpContent API (confirmed: a
        // TryAddWithoutValidation raw string for the well-known Content-Type header is still
        // normalized the same way on retrieval/serialization). Assert that reformatted value
        // directly, plus the semantic odata=verbose parameter, rather than a literal space-free
        // string no .NET HttpClient can actually send.
        Assert.Equal("application/json; odata=verbose", Assert.Single(captured.Content!.Headers.GetValues("Content-Type")));
        var odataParam = Assert.Single(captured.Content.Headers.ContentType!.Parameters, p => p.Name == "odata");
        Assert.Equal("verbose", odataParam.Value);
        Assert.True(captured.Headers.TryGetValues("X-RequestDigest", out var digestValues));
        Assert.Equal("test-digest-value", Assert.Single(digestValues!));
        Assert.Equal(IndexerSharePointClient.BuildChangesSinceTokenRequestBody(null), capturedBody);
    }

    [Fact]
    public async Task GetListItemChangesSinceTokenRawAsync_NonSuccessStatus_LogsTruncatedResponseBody()
    {
        var longBody = new string('x', 800);
        var handler = new FakeHandler(request =>
        {
            if (request.RequestUri!.AbsolutePath.EndsWith("contextinfo"))
            {
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = new StringContent("""{"d":{"GetContextWebInformation":{"FormDigestValue":"test-digest-value"}}}""", Encoding.UTF8, "application/json")
                };
            }

            return new HttpResponseMessage(HttpStatusCode.BadRequest)
            {
                Content = new StringContent(longBody, Encoding.UTF8, "application/json")
            };
        });

        var logger = new CapturingLogger();
        var http = new HttpClient(handler) { BaseAddress = new Uri("http://masked.example/") };
        var client = new IndexerSharePointClient(http, logger);

        await Assert.ThrowsAsync<SPMCP.Indexer.ChangeTracking.SharePointChangeTrackingException>(
            () => client.GetListItemChangesSinceTokenRawAsync("8e441157-8bd4-41bd-b9b3-1e57f5688acd", null, null, CancellationToken.None));

        var warning = Assert.Single(logger.Warnings);
        // The body is truncated to 500 chars before being embedded in the formatted log message,
        // so the message itself is longer than 500; assert the embedded body segment instead.
        Assert.DoesNotContain(new string('x', 501), warning);
        Assert.Contains(new string('x', 500), warning);
    }

    private sealed class FakeHandler : HttpMessageHandler
    {
        private readonly Func<HttpRequestMessage, HttpResponseMessage> _respond;
        public FakeHandler(Func<HttpRequestMessage, HttpResponseMessage> respond) => _respond = respond;

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
            => Task.FromResult(_respond(request));
    }

    // Minimal ILogger<T> capturing just formatted Warning messages, so the truncated response
    // body test above can assert on the logged text without a full logging framework dependency.
    private sealed class CapturingLogger : Microsoft.Extensions.Logging.ILogger<IndexerSharePointClient>
    {
        public List<string> Warnings { get; } = new();

        public IDisposable? BeginScope<TState>(TState state) where TState : notnull => null;
        public bool IsEnabled(Microsoft.Extensions.Logging.LogLevel logLevel) => true;

        public void Log<TState>(Microsoft.Extensions.Logging.LogLevel logLevel, Microsoft.Extensions.Logging.EventId eventId, TState state, Exception? exception, Func<TState, Exception?, string> formatter)
        {
            if (logLevel == Microsoft.Extensions.Logging.LogLevel.Warning)
                Warnings.Add(formatter(state, exception));
        }
    }
}
