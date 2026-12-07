using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using SPMCP.Indexer.ChangeTracking;

namespace SPMCP.Indexer
{
    public sealed class SharePointClient
    {
        private readonly HttpClient _http;
        public SharePointClient(HttpClient http) => _http = http;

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
            var queryOptionsXml = BuildQueryOptionsXml(pagingInfo);
            var bodyObj = new
            {
                query = new
                {
                    __metadata = new { type = "SP.ChangeLogItemQuery" },
                    QueryOptions = queryOptionsXml,
                    ChangeToken = changeToken
                }
            };
            var json = JsonSerializer.Serialize(bodyObj);
            var digest = await GetFormDigestAsync(ct);

            var request = new HttpRequestMessage(HttpMethod.Post, $"_api/web/Lists(guid'{listId}')/GetListItemChangesSinceToken")
            {
                Content = new StringContent(json, Encoding.UTF8, "application/json")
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

        // NOTE: multi-page continuation via Paging/ListItemCollectionPositionNext was NOT
        // independently live-validated against this environment; see
        // docs/INCREMENTAL_CRAWL_DESIGN.md "Known limitations".
        private static string BuildQueryOptionsXml(string? pagingInfo)
        {
            var paging = string.IsNullOrEmpty(pagingInfo)
                ? ""
                : $"<Paging ListItemCollectionPositionNext=\"{System.Security.SecurityElement.Escape(pagingInfo)}\" />";
            return $"<QueryOptions><IncludeMandatoryColumns>FALSE</IncludeMandatoryColumns>{paging}</QueryOptions>";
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
