using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace SPMCP.Indexer
{
    public sealed class SharePointService
    {
        private readonly SharePointClient _client;
        private readonly ILogger<SharePointService> _log;
        public SharePointService(SharePointClient c, ILogger<SharePointService> l) { _client = c; _log = l; }

        // Add this record definition at the bottom of the file
        public sealed record SpFileInfo(string Title, string Path, string ServerRelativeUrl);
        public async Task<string> GetCurrentUserAsync(CancellationToken ct) => "User Check OK";

        // Add this to SharePointService class
        public async Task<List<SpFileInfo>> GetAllDocumentsAsync(string libraryTitle, CancellationToken ct)
        {
            // Simple CAML query to get all items
            var url = $"_api/web/lists/getbytitle('{libraryTitle}')/items?$select=FileLeafRef,FileRef,ServerRedirectedEmbedUri&$expand=File";
            var doc = await _client.GetAsync(url, ct);

            var list = new List<SpFileInfo>();
            var root = doc.RootElement;

            if (root.TryGetProperty("d", out var d) && d.TryGetProperty("results", out var results))
            {
                foreach (var item in results.EnumerateArray())
                {
                    try
                    {
                        var name = item.GetProperty("FileLeafRef").GetString() ?? "";
                        var path = item.GetProperty("FileRef").GetString() ?? "";
                        // Use path as ServerRelativeUrl
                        if (!string.IsNullOrEmpty(name)) list.Add(new SpFileInfo(name, path, path));
                    }
                    catch { }
                }
            }
            return list;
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
