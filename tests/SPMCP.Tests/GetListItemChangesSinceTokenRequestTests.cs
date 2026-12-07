using System.Net;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Microsoft.Extensions.Logging.Abstractions;
// Plain "SharePointClient" resolves to the global-namespace server-side class first (global
// namespace is searched before usings), so this alias is required to unambiguously reach the
// indexer's namespaced SPMCP.Indexer.SharePointClient under test here.
using IndexerSharePointClient = SPMCP.Indexer.SharePointClient;

namespace SPMCP.Tests;

// Defect: a raw capture of the indexer's live outgoing GetListItemChangesSinceToken request showed
// QueryOptions serialized as the bare literal string "TRUE" (no XML wrapper), which SharePoint
// rejected with HTTP 500 ("Data at the root level is invalid"); a body with QueryOptions as a bare
// "TRUE" has never returned 200 in this environment, so no such fallback is kept anywhere.
// GetListItemChangesSinceToken's documented contract requires QueryOptions to always be exactly one
// well-formed <QueryOptions> XML root element -- the previous "TRUE" shortcut (and the test
// expectations that matched it) was wrong. BuildChangesSinceTokenRequestBody is the pure
// body-construction helper extracted from
// IndexerSharePointClient.GetListItemChangesSinceTokenRawAsync so this exact shape can be asserted
// directly; GetListItemChangesSinceTokenRawAsync_SendsExpectedHeadersAndBody below drives the
// method end-to-end through a fake HttpMessageHandler to also confirm the three required headers
// (Accept, Content-Type, X-RequestDigest) reach the actual HTTP request.
public class GetListItemChangesSinceTokenRequestTests
{
    private const string ExpectedQueryOptionsXml =
        "<QueryOptions><IncludeMandatoryColumns>TRUE</IncludeMandatoryColumns></QueryOptions>";

    [Fact]
    public void BuildChangesSinceTokenRequestBody_NullToken_EmitsFullQueryOptionsXmlVerbatim()
    {
        var actual = IndexerSharePointClient.BuildChangesSinceTokenRequestBody(null);

        using var doc = JsonDocument.Parse(actual);
        var query = doc.RootElement.GetProperty("query");
        Assert.Equal("SP.ChangeLogItemQuery", query.GetProperty("__metadata").GetProperty("type").GetString());
        Assert.Equal(JsonValueKind.Null, query.GetProperty("ChangeToken").ValueKind);
        Assert.Equal("", query.GetProperty("Query").GetString());
        var queryOptions = query.GetProperty("QueryOptions").GetString();
        // Assert the decoded QueryOptions value, not the raw JSON text: System.Text.Json's default
        // encoder escapes '<'/'>' as \u003C/\u003E, which is a correct, equivalent wire
        // representation (SharePoint decodes JSON before parsing the embedded XML) but would make a
        // literal-string comparison encoder-implementation-dependent rather than a real content check.
        Assert.Equal(ExpectedQueryOptionsXml, queryOptions);
        // QueryOptions must be exactly one well-formed XML element, never a bare "TRUE"/boolean-like
        // placeholder and never double-wrapped; parsing confirms a single <QueryOptions> root.
        Assert.Equal("QueryOptions", XDocument.Parse(queryOptions!).Root!.Name.LocalName);
    }

    [Fact]
    public void BuildChangesSinceTokenRequestBody_WithToken_EmitsFullQueryOptionsXmlVerbatim()
    {
        const string token = "1;3;8e441157-8bd4-41bd-b9b3-1e57f5688acd;638700000000000000;123";
        var actual = IndexerSharePointClient.BuildChangesSinceTokenRequestBody(token);

        using var doc = JsonDocument.Parse(actual);
        var query = doc.RootElement.GetProperty("query");
        Assert.Equal("SP.ChangeLogItemQuery", query.GetProperty("__metadata").GetProperty("type").GetString());
        Assert.Equal(token, query.GetProperty("ChangeToken").GetString());
        Assert.Equal("", query.GetProperty("Query").GetString());
        var queryOptions = query.GetProperty("QueryOptions").GetString();
        Assert.Equal(ExpectedQueryOptionsXml, queryOptions);
        Assert.Equal("QueryOptions", XDocument.Parse(queryOptions!).Root!.Name.LocalName);
    }

    [Fact]
    public void BuildChangesSinceTokenRequestBody_WithPagingInfo_EmitsSingleQueryOptionsElementWithPagingChild()
    {
        var actual = IndexerSharePointClient.BuildChangesSinceTokenRequestBody(null, "token;123");

        using var doc = JsonDocument.Parse(actual);
        var queryOptions = doc.RootElement.GetProperty("query").GetProperty("QueryOptions").GetString();
        Assert.Equal(
            "<QueryOptions><IncludeMandatoryColumns>TRUE</IncludeMandatoryColumns>" +
            "<Paging ListItemCollectionPositionNext=\"token;123\" /></QueryOptions>",
            queryOptions);
        // Confirm BuildQueryOptionsXml produced the <Paging> child inside the single <QueryOptions>
        // root rather than wrapping an already-complete <QueryOptions> element a second time.
        var root = XDocument.Parse(queryOptions!).Root!;
        Assert.Equal("QueryOptions", root.Name.LocalName);
        Assert.Single(root.Elements("Paging"));
        Assert.Empty(root.Descendants("QueryOptions"));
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
