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
        public async Task<List<SpFileInfo>> GetAllDocumentsAsync(string libraryTitle, CancellationToken ct)
        {
            var list = new List<SpFileInfo>();
            // Id/GUID/FSObjType are needed to build the item-id->url checkpoint map and to skip
            // folder rows; $top bounds each page below SharePoint's default list-view threshold
            // while __next (below) follows further pages instead of silently truncating large
            // libraries, which the prior unpaginated query did.
            string? url = $"_api/web/lists/getbytitle('{libraryTitle}')/items?$select=Id,GUID,FileLeafRef,FileRef,FSObjType,ServerRedirectedEmbedUri&$expand=File&$top=2000";

            while (!string.IsNullOrEmpty(url))
            {
                var doc = await _client.GetAsync(url, ct);
                var root = doc.RootElement;
                url = null;

                if (!root.TryGetProperty("d", out var d)) break;

                if (d.TryGetProperty("results", out var results))
                {
                    foreach (var item in results.EnumerateArray())
                    {
                        try
                        {
                            if (item.TryGetProperty("FSObjType", out var fsoProp) && fsoProp.GetString() == "1")
                                continue; // folder, not a document

                            var name = item.GetProperty("FileLeafRef").GetString() ?? "";
                            var path = item.GetProperty("FileRef").GetString() ?? "";
                            int? itemId = item.TryGetProperty("Id", out var idProp) && idProp.TryGetInt32(out var idVal) ? idVal : null;
                            string? uniqueId = item.TryGetProperty("GUID", out var guidProp) ? guidProp.GetString() : null;
                            // Use path as ServerRelativeUrl
                            if (!string.IsNullOrEmpty(name)) list.Add(new SpFileInfo(name, path, path, itemId, uniqueId));
                        }
                        catch { }
                    }
                }

                // odata=verbose paging marker: SharePoint returns the next page's absolute URL here
                // when the result set was truncated by $top/the list-view threshold.
                if (d.TryGetProperty("__next", out var nextProp))
                {
                    var next = nextProp.GetString();
                    if (!string.IsNullOrEmpty(next)) url = next;
                }
            }
            return list;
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
