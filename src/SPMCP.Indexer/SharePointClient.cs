using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.Extensions.Logging;
using SPMCP.Indexer.ChangeTracking;

namespace SPMCP.Indexer
{
    public sealed class SharePointClient
    {
        private readonly HttpClient _http;
        private readonly ILogger<SharePointClient> _log;
        public SharePointClient(HttpClient http, ILogger<SharePointClient> log) { _http = http; _log = log; }

        public async Task<JsonDocument> GetAsync(string url, CancellationToken ct)
        {
            using var resp = await _http.GetAsync(url, ct);
            await EnsureSuccess(resp, url);
            return await JsonDocument.ParseAsync(await resp.Content.ReadAsStreamAsync(ct), cancellationToken: ct);
        }

        // Resolves the library's stable list GUID so the checkpoint can detect a library that was
        // deleted and recreated under the same title (a new GUID invalidates the old checkpoint).
        public async Task<string> GetListIdAsync(string libraryTitle, CancellationToken ct)
        {
            var url = $"_api/web/lists/getbytitle('{Uri.EscapeDataString(libraryTitle)}')?$select=Id";
            var doc = await GetAsync(url, ct);
            if (doc.RootElement.TryGetProperty("d", out var d) && d.TryGetProperty("Id", out var idProp))
            {
                var id = idProp.GetString();
                if (!string.IsNullOrEmpty(id)) return id;
            }
            throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.MalformedResponse, $"Could not resolve list GUID for library '{libraryTitle}'.");
        }

        // Calls GetListItemChangesSinceToken and returns the raw XML body. This is the only
        // endpoint in this client that returns XML (the rest of the codebase uses
        // application/json;odata=verbose) -- parsing is handled separately by
        // SharePointChangeXmlParser so this method stays a thin, classified HTTP call.
        public async Task<string> GetListItemChangesSinceTokenRawAsync(string listId, string? changeToken, string? pagingInfo, CancellationToken ct)
        {
            var json = BuildChangesSinceTokenRequestBody(changeToken, pagingInfo);
            var digest = await GetFormDigestAsync(ct);

            // Build the content via the (content, encoding) constructor only -- the 3-arg
            // StringContent(content, encoding, mediaType) overload drops the odata parameter
            // entirely (it only accepts a bare media type), which is a stronger failure than the
            // space HttpClient's own MediaTypeHeaderValue.ToString() inserts after ';' when the
            // ContentType property is assigned below. SharePoint's OData parser was independently
            // verified to accept that reformatted ("application/json; odata=verbose") value when
            // sent this way -- the actual defect was the missing odata=verbose parameter, not the
            // whitespace.
            var content = new StringContent(json, Encoding.UTF8);
            content.Headers.ContentType = MediaTypeHeaderValue.Parse("application/json;odata=verbose");

            var request = new HttpRequestMessage(HttpMethod.Post, $"_api/web/Lists(guid'{listId}')/GetListItemChangesSinceToken")
            {
                Content = content
            };
            request.Headers.TryAddWithoutValidation("Accept", "application/xml, text/xml, */*");
            if (!string.IsNullOrEmpty(digest)) request.Headers.Add("X-RequestDigest", digest);

            HttpResponseMessage resp;
            try
            {
                resp = await _http.SendAsync(request, ct);
            }
            catch (TaskCanceledException ex) when (!ct.IsCancellationRequested)
            {
                throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.Timeout, "Timed out calling GetListItemChangesSinceToken.", ex);
            }
            catch (HttpRequestException ex)
            {
                throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.Unknown, "Network error calling GetListItemChangesSinceToken.", ex);
            }

            using (resp)
            {
                if (!resp.IsSuccessStatusCode)
                {
                    // Surface SharePoint's own error text (truncated) so a 400/403/etc. is
                    // diagnosable from the log instead of only the bare status code.
                    string body;
                    try { body = await resp.Content.ReadAsStringAsync(ct); }
                    catch { body = ""; }
                    var truncated = body.Length > 500 ? body.Substring(0, 500) : body;
                    _log.LogWarning("GetListItemChangesSinceToken returned HTTP {StatusCode}: {Body}", (int)resp.StatusCode, truncated);
                }

                if (resp.StatusCode == HttpStatusCode.Unauthorized)
                    throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.Authentication, "Authentication failed calling GetListItemChangesSinceToken (401).");
                if (resp.StatusCode == HttpStatusCode.Forbidden)
                    throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.Authorization, "Authorization failed calling GetListItemChangesSinceToken (403).");
                if ((int)resp.StatusCode == 429)
                    throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.Throttled, "SharePoint throttled GetListItemChangesSinceToken (429).");
                if ((int)resp.StatusCode >= 500)
                    throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.ServerError, $"SharePoint returned {(int)resp.StatusCode} for GetListItemChangesSinceToken.");
                if (!resp.IsSuccessStatusCode)
                    throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.Unknown, $"GetListItemChangesSinceToken failed with HTTP {(int)resp.StatusCode}.");

                return await resp.Content.ReadAsStringAsync(ct);
            }
        }

        // Pure body-construction helper, extracted so the exact serialized JSON sent to SharePoint
        // can be asserted in tests without a live HTTP call. A raw capture of the live outgoing
        // request showed QueryOptions serialized as the bare literal string "TRUE" -- no XML
        // wrapper -- which SharePoint's GetListItemChangesSinceToken rejects with HTTP 500 ("Data
        // at the root level is invalid"); a body with QueryOptions as a bare "TRUE" has never
        // returned 200 in this environment, so no such fallback is kept. This API's documented
        // contract requires QueryOptions to be exactly one well-formed <QueryOptions> XML element,
        // always, even when there is nothing to page through -- never substituted with a bare
        // "TRUE"/boolean-like placeholder -- and the resulting XML string passed to
        // JsonSerializer.Serialize verbatim: no tag stripping, no additional XML/HTML encoding, no
        // "innerText" extraction. QueryOptions is built exactly once via BuildQueryOptionsXml below,
        // which both produces and returns the single <QueryOptions> root element directly (the
        // paging branch adds the <Paging> child inside that same element rather than wrapping it a
        // second time). The anonymous object below is serialized with System.Text.Json's default
        // encoder, which escapes '<'/'>' as \u003C/\u003E in the JSON output; SharePoint decodes
        // JSON before parsing the embedded XML, so the escaped form is equivalent to the literal
        // angle brackets on the wire.
        public static string BuildChangesSinceTokenRequestBody(string? changeToken, string? pagingInfo = null)
        {
            var bodyObj = new
            {
                query = new
                {
                    __metadata = new { type = "SP.ChangeLogItemQuery" },
                    ChangeToken = changeToken,
                    Query = "",
                    QueryOptions = BuildQueryOptionsXml(pagingInfo)
                }
            };
            return JsonSerializer.Serialize(bodyObj);
        }

        // Returns the single, well-formed <QueryOptions> root element required by
        // GetListItemChangesSinceToken. IncludeMandatoryColumns is TRUE (not FALSE) -- independently
        // verified as required in this environment to include file metadata on changed/added rows.
        // NOTE: multi-page continuation via Paging/ListItemCollectionPositionNext was NOT
        // independently live-validated against this environment; see
        // docs/INCREMENTAL_CRAWL_DESIGN.md "Known limitations".
        private static string BuildQueryOptionsXml(string? pagingInfo)
        {
            var paging = string.IsNullOrEmpty(pagingInfo)
                ? ""
                : $"<Paging ListItemCollectionPositionNext=\"{System.Security.SecurityElement.Escape(pagingInfo)}\" />";
            return $"<QueryOptions><IncludeMandatoryColumns>TRUE</IncludeMandatoryColumns>{paging}</QueryOptions>";
        }

        private async Task<string> GetFormDigestAsync(CancellationToken ct)
        {
            try
            {
                var request = new HttpRequestMessage(HttpMethod.Post, "_api/contextinfo");
                request.Content = new StringContent("", Encoding.UTF8, "application/json");
                using var resp = await _http.SendAsync(request, ct);
                if (!resp.IsSuccessStatusCode) return "";
                var json = await JsonDocument.ParseAsync(await resp.Content.ReadAsStreamAsync(ct));
                return json.RootElement.GetProperty("d").GetProperty("GetContextWebInformation").GetProperty("FormDigestValue").GetString() ?? "";
            }
            catch { return ""; }
        }

        public async Task<JsonDocument> PostQueryAsync(object payload, CancellationToken ct)
        {
            var digest = await GetFormDigestAsync(ct);
            var json = JsonSerializer.Serialize(payload);
            var request = new HttpRequestMessage(HttpMethod.Post, "_api/search/postquery");
            request.Content = new StringContent(json, Encoding.UTF8, "application/json");
            if (!string.IsNullOrEmpty(digest)) request.Headers.Add("X-RequestDigest", digest);
            using var resp = await _http.SendAsync(request, ct);
            await EnsureSuccess(resp, "postquery");
            return await JsonDocument.ParseAsync(await resp.Content.ReadAsStreamAsync(ct), cancellationToken: ct);
        }

        public async Task<Stream> GetFileAsync(string fileUrl, string? siteBaseUrl, CancellationToken ct)
        {
            var apiRoot = !string.IsNullOrEmpty(siteBaseUrl) ? siteBaseUrl.TrimEnd('/') : _http.BaseAddress?.ToString().TrimEnd('/') ?? "";
            var cleanUrl = Uri.UnescapeDataString(fileUrl);
            string serverRelativePath;
            try { var uri = new Uri(cleanUrl.StartsWith("http") ? cleanUrl : "http://dummy" + cleanUrl); serverRelativePath = uri.LocalPath; } catch { serverRelativePath = cleanUrl; }
            var segments = serverRelativePath.Split(new[] { '/' }, StringSplitOptions.None);
            var safePath = string.Join("/", segments.Select(s => Uri.EscapeDataString(s)));
            var requestUrl = $"{apiRoot}/_api/web/GetFileByServerRelativeUrl('{safePath}')/$value";
            var resp = await _http.GetAsync(requestUrl, ct);
            if (!resp.IsSuccessStatusCode) throw new HttpRequestException($"Download Failed {resp.StatusCode}");
            return await resp.Content.ReadAsStreamAsync(ct);
        }

        private async Task EnsureSuccess(HttpResponseMessage r, string u) { if (!r.IsSuccessStatusCode) throw new HttpRequestException($"HTTP {r.StatusCode} for {u}"); }
    }

}
