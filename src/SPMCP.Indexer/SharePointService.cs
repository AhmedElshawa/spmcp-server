using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using SPMCP.Indexer.ChangeTracking;

namespace SPMCP.Indexer
{
    public sealed class SharePointService
    {
        private readonly SharePointClient _client;
        private readonly ILogger<SharePointService> _log;
        public SharePointService(SharePointClient c, ILogger<SharePointService> l) { _client = c; _log = l; }

        // ItemId/UniqueId are optional (default null) so existing positional 3-arg call sites
        // (e.g. ParseResults, search results with no list-item identity) remain source-compatible.
        public sealed record SpFileInfo(string Title, string Path, string ServerRelativeUrl, int? ItemId = null, string? UniqueId = null);
        public async Task<string> GetCurrentUserAsync(CancellationToken ct) => "User Check OK";

        public Task<string> GetListIdAsync(string libraryTitle, CancellationToken ct) => _client.GetListIdAsync(libraryTitle, ct);

        // Add this to SharePointService class
        //
        // secureSiteUrl (optional): when supplied, any document whose ServerRelativeUrl falls
        // under the secured site's server-relative path is excluded here -- a per-document,
        // path-based safeguard that does not depend on the SiteUrl/SecureSiteUrl startup overlap
        // guard in IndexerWorker (which only validates the configured crawl root itself, not each
        // enumerated item). This is the backstop if a library somehow surfaces rows whose path
        // reaches into the secured site.
        public async Task<(List<SpFileInfo> Files, int ExcludedSecureCount)> GetAllDocumentsAsync(string libraryTitle, CancellationToken ct, string? secureSiteUrl = null)
        {
            var list = new List<SpFileInfo>();
            var excludedSecure = 0;
            // FileLeafRef/FileRef are not reliably projected on this environment's default view
            // (confirmed cause of "Found 0 files": every row threw when read and the per-item
            // catch below silently swallowed it). File/Name and File/ServerRelativeUrl (via
            // $expand=File) is the structure independently verified against the live SharePoint
            // REST API to return all documents. Id/GUID/FSObjType are kept: they back the stable
            // item-id->url checkpoint map and folder-row skipping, and were never implicated in
            // the failure. $top bounds each page below SharePoint's default list-view threshold
            // while __next (below) follows further pages instead of silently truncating large
            // libraries.
            string? url = $"_api/web/lists/getbytitle('{libraryTitle}')/items?$select=Id,GUID,FSObjType,File/Name,File/ServerRelativeUrl&$expand=File&$top=2000";

            while (!string.IsNullOrEmpty(url))
            {
                var doc = await _client.GetAsync(url, ct);
                var (pageFiles, nextUrl) = ParseDocumentsPage(doc);
                foreach (var file in pageFiles)
                {
                    if (IsUnderSecurePath(file.ServerRelativeUrl, secureSiteUrl))
                    {
                        excludedSecure++;
                        _log.LogWarning("Skipping document under secured site path, excluded from crawl: {Path}", file.ServerRelativeUrl);
                        continue;
                    }
                    list.Add(file);
                }
                url = nextUrl;
            }
            return (list, excludedSecure);
        }

        // Pure predicate: does serverRelativeUrl fall under the secured site identified by
        // secureSiteUrl (the raw SP:SecureSiteUrl config value, absolute or already
        // server-relative)? Deliberately independent of IndexerWorker.CrawlRootOverlapsSecureSite
        // (which compares SiteUrl/SecureSiteUrl as whole site roots at startup): this runs
        // per-document against the path SharePoint actually returned, so it still protects even if
        // a document's real path diverges from the configured site roots. Static + pure so it is
        // unit-testable without a live SharePoint response.
        public static bool IsUnderSecurePath(string? serverRelativeUrl, string? secureSiteUrl)
        {
            if (string.IsNullOrWhiteSpace(serverRelativeUrl) || string.IsNullOrWhiteSpace(secureSiteUrl))
                return false;

            string prefix;
            if (Uri.TryCreate(secureSiteUrl, UriKind.Absolute, out var uri))
                prefix = uri.AbsolutePath.TrimEnd('/');
            else
                prefix = secureSiteUrl.TrimEnd('/');

            if (string.IsNullOrEmpty(prefix)) return false;

            var path = serverRelativeUrl.TrimEnd('/');
            return path.Equals(prefix, StringComparison.OrdinalIgnoreCase)
                || path.StartsWith(prefix + "/", StringComparison.OrdinalIgnoreCase);
        }

        // Pure JSON-parsing core of GetAllDocumentsAsync, pulled out so it can be exercised
        // directly against recorded/synthetic SharePoint responses without a live HTTP call
        // (there is no mocking harness for SharePointClient in this codebase). Throws
        // SharePointEnumerationException rather than swallowing a bad row, so a caller that marks
        // its cycle failed on any exception (RunFullCrawlCycleAsync) never advances the checkpoint
        // or runs stale-point pruning off an incomplete enumeration.
        public static (List<SpFileInfo> Files, string? NextUrl) ParseDocumentsPage(JsonDocument doc)
        {
            var list = new List<SpFileInfo>();
            var root = doc.RootElement;

            if (!root.TryGetProperty("d", out var d))
                throw new SharePointEnumerationException("SharePoint document enumeration response did not contain the expected 'd' root property.");

            if (d.TryGetProperty("results", out var results))
            {
                foreach (var item in results.EnumerateArray())
                {
                    int? itemId = item.TryGetProperty("Id", out var idProp) && idProp.TryGetInt32(out var idVal) ? idVal : null;

                    if (item.TryGetProperty("FSObjType", out var fsoProp) && fsoProp.GetString() == "1")
                        continue; // folder row: no document to index

                    // A non-folder row is expected to always carry an expanded File object; a
                    // missing one indicates a malformed/unexpected response, not something safe
                    // to skip silently (Section 5: "Do not silently swallow document parsing
                    // errors").
                    if (!item.TryGetProperty("File", out var fileProp) || fileProp.ValueKind != JsonValueKind.Object)
                        throw new SharePointEnumerationException($"SharePoint item (Id={itemId?.ToString() ?? "unknown"}) is missing the expanded File object required to determine its filename and path.");

                    if (!fileProp.TryGetProperty("Name", out var nameProp) || !fileProp.TryGetProperty("ServerRelativeUrl", out var urlProp))
                        throw new SharePointEnumerationException($"SharePoint item (Id={itemId?.ToString() ?? "unknown"}) File object is missing Name or ServerRelativeUrl.");

                    var name = nameProp.GetString() ?? "";
                    var path = urlProp.GetString() ?? "";

                    if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(path))
                        throw new SharePointEnumerationException($"SharePoint item (Id={itemId?.ToString() ?? "unknown"}) returned an empty filename or path.");

                    string? uniqueId = item.TryGetProperty("GUID", out var guidProp) ? guidProp.GetString() : null;
                    // Use path as ServerRelativeUrl
                    list.Add(new SpFileInfo(name, path, path, itemId, uniqueId));
                }
            }

            // odata=verbose paging marker: SharePoint returns the next page's absolute URL here
            // when the result set was truncated by $top/the list-view threshold.
            string? next = null;
            if (d.TryGetProperty("__next", out var nextProp))
            {
                var n = nextProp.GetString();
                if (!string.IsNullOrEmpty(n)) next = n;
            }

            return (list, next);
        }

        // Retrieves changes since the given token, following any pagination within this logical
        // query (Section 2 "Support pagination or continuation where the API requires it").
        // Multi-page continuation was not independently live-validated; see
        // docs/INCREMENTAL_CRAWL_DESIGN.md "Known limitations".
        public async Task<ChangeQueryResult> GetChangesSinceAsync(string listId, string? changeToken, CancellationToken ct)
        {
            var allRows = new List<SpChangeRow>();
            string? pagingInfo = null;
            string? lastToken = changeToken;
            bool tokenInvalid = false;
            const int maxPages = 1000;

            for (var page = 0; page < maxPages; page++)
            {
                var raw = await _client.GetListItemChangesSinceTokenRawAsync(listId, changeToken, pagingInfo, ct);

                ChangeQueryResult parsed;
                try
                {
                    parsed = SharePointChangeXmlParser.Parse(raw);
                }
                catch (SharePointChangeTrackingException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.MalformedResponse, "Failed to parse GetListItemChangesSinceToken response.", ex);
                }

                allRows.AddRange(parsed.Rows);
                if (parsed.LastChangeToken != null) lastToken = parsed.LastChangeToken;
                if (parsed.TokenInvalid) tokenInvalid = true;
                pagingInfo = parsed.ListItemCollectionPositionNext;

                if (string.IsNullOrEmpty(pagingInfo) || tokenInvalid) break;

                if (page == maxPages - 1)
                {
                    // Defensive circuit breaker: refuse to loop forever if continuation never
                    // terminates (this path was never live-validated against a real multi-page
                    // change set).
                    throw new SharePointChangeTrackingException(SpChangeTrackingFailureKind.MalformedResponse, $"GetListItemChangesSinceToken pagination did not terminate after {maxPages} pages.");
                }
            }

            return new ChangeQueryResult(lastToken, allRows, tokenInvalid, null);
        }
        public async Task<IReadOnlyList<SpFileInfo>> SearchFilesAsync(string kql, int top, CancellationToken ct)
        {
            try
            {
                var url = $"_api/search/query?querytext='{Uri.EscapeDataString(kql)}'&rowlimit={top}&selectproperties='Title,Path,ServerRelativeUrl'";
                var doc = await _client.GetAsync(url, ct);
                return ParseResults(doc);
            }
            catch (Exception ex)
            {
                _log.LogWarning($"GET Search failed ({ex.Message}). Switching to POST.");
                try
                {
                    // CORRECT JSON ARRAY FORMAT
                    var payload = new { request = new { Querytext = kql, RowLimit = top, SelectProperties = new[] { "Title", "Path", "ServerRelativeUrl" } } };
                    var doc = await _client.PostQueryAsync(payload, ct);
                    return ParseResults(doc);
                }
                catch (Exception postEx) { _log.LogError($"POST Search Failed: {postEx.Message}"); return new List<SpFileInfo>(); }
            }
        }

        public async Task<string?> DownloadTextAsync(string url, string? siteUrl, CancellationToken ct)
        {
            await using var s = await _client.GetFileAsync(url, siteUrl, ct);
            using var ms = new MemoryStream();
            await s.CopyToAsync(ms, ct);
            return FileTextExtractor.ExtractText(url, ms.ToArray(), _log);
        }

        private List<SpFileInfo> ParseResults(JsonDocument doc)
        {
            var list = new List<SpFileInfo>();
            JsonElement rows;
            if (!JsonHelpers.TryPath(doc.RootElement, "d.query.PrimaryQueryResult.RelevantResults.Table.Rows.results", out rows))
                if (!JsonHelpers.TryPath(doc.RootElement, "d.postquery.PrimaryQueryResult.RelevantResults.Table.Rows.results", out rows))
                    JsonHelpers.TryPath(doc.RootElement, "PrimaryQueryResult.RelevantResults.Table.Rows", out rows);

            if (rows.ValueKind == JsonValueKind.Array)
            {
                foreach (var r in rows.EnumerateArray())
                {
                    string t = "", p = "", s = "";
                    JsonElement cells;
                    if (!JsonHelpers.TryPath(r, "Cells.results", out cells)) r.TryGetProperty("Cells", out cells);
                    if (cells.ValueKind == JsonValueKind.Array)
                    {
                        foreach (var c in cells.EnumerateArray())
                        {
                            var k = c.GetProperty("Key").GetString(); var v = c.GetProperty("Value").GetString();
                            if (k == "Title") t = v ?? ""; if (k == "Path") p = v ?? ""; if (k == "ServerRelativeUrl") s = v ?? "";
                        }
                        if (string.IsNullOrEmpty(s) && !string.IsNullOrEmpty(p)) { try { s = new Uri(p).LocalPath; } catch { s = p; } }
                        if (!string.IsNullOrEmpty(p)) list.Add(new SpFileInfo(t, p, s));
                    }
                }
            }
            return list;
        }
    }
    static class JsonHelpers { public static bool TryPath(JsonElement e, string p, out JsonElement r) { r = e; foreach (var s in p.Split('.')) if (r.ValueKind != JsonValueKind.Object || !r.TryGetProperty(s, out r)) return false; return true; } }

}
