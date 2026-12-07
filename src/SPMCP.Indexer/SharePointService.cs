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
        public async Task<(List<SpFileInfo> Files, int ExcludedSecureCount, int ParseFailedCount)> GetAllDocumentsAsync(string libraryTitle, CancellationToken ct, string? secureSiteUrl = null)
        {
            var list = new List<SpFileInfo>();
            var excludedSecure = 0;
            var parseFailed = 0;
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
                var (pageFiles, nextUrl, parseFailures) = ParseDocumentsPage(doc);
                foreach (var failure in parseFailures)
                {
                    parseFailed++;
                    // Item Id only -- never log document content or other row data here.
                    _log.LogWarning("Could not parse SharePoint item row (Id={ItemId}): {Reason}", failure.ItemId?.ToString() ?? "unknown", failure.Reason);
                }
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
            return (list, excludedSecure, parseFailed);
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

        // Canonicalizes a document path into the single, host-free server-relative-URL form used
        // as the document identity everywhere downstream: GetFileByServerRelativeUrl downloads,
        // IsUnderSecurePath exclusion, and the checkpoint's itemUrls map.
        //
        // This exists because the two sources of document paths in this codebase disagree on
        // shape: full-crawl File/ServerRelativeUrl values (see ParseDocumentsPage) are already
        // canonical ("/Shared Documents/x.docx"), while ows_FileRef change-tracking values (see
        // SharePointChangeXmlParser, stripped of their "id;#" lookup prefix) are returned by
        // SharePoint WITHOUT a leading slash ("Shared Documents/x.docx") -- live-observed root
        // cause of GetFileByServerRelativeUrl returning HTTP 400 for every incremental
        // add/modify/rename. Called at IndexerWorker.ClassifyChange, the one boundary where a raw
        // change row becomes a document identity, so every downstream consumer (classification's
        // own previousUrl comparison, IsUnderSecurePath, and the actual download) agrees on the
        // same canonical value.
        //
        // Returns null (reject) rather than guessing for anything that is not a safe, relative,
        // non-traversing path: an absolute URL/different host, a protocol-relative "//host/..." or
        // UNC "\\host\..." path, or ".." traversal (checked both literally and
        // percent-decoded, so an encoded "%2e%2e" attempt is caught the same way). Percent-encoded
        // sequences and non-ASCII (Arabic/Unicode) characters already present in the input are left
        // byte-for-byte untouched -- only the leading-slash shape is normalized.
        public static string? NormalizeServerRelativePath(string? rawPath)
        {
            if (string.IsNullOrWhiteSpace(rawPath)) return null;
            var path = rawPath.Trim();

            // A server-relative path must never carry a scheme/host: accepting an absolute URL or
            // a protocol-relative "//host/..." / UNC "\\host\..." value here would let a crafted
            // change row redirect the subsequent download to an unexpected server.
            if (Uri.TryCreate(path, UriKind.Absolute, out _)) return null;
            if (path.StartsWith("//", StringComparison.Ordinal)) return null;
            if (path.StartsWith(@"\\", StringComparison.Ordinal)) return null;

            // Defense-in-depth: a real SharePoint path never contains raw control characters.
            if (path.Any(char.IsControl)) return null;

            // Add the single leading slash the slash-less change-tracking shape is missing (a
            // path already starting with exactly one slash is left as-is); two or more leading
            // slashes were already rejected above as protocol-relative.
            var canonical = "/" + path.TrimStart('/');

            if (ContainsTraversalSegment(canonical)) return null;
            string decoded;
            try { decoded = Uri.UnescapeDataString(canonical); } catch { return null; }
            if (ContainsTraversalSegment(decoded)) return null;

            return canonical;
        }

        private static bool ContainsTraversalSegment(string path) =>
            path.Split('/').Any(segment => segment is ".." or ".");

        // One row that could not be parsed into a SpFileInfo. Reason is a short diagnostic string
        // only (no document content/paths beyond what is already identifying) so callers can log
        // it directly at Warning per Section 11 ("Do not log document contents...").
        public sealed record DocumentParseFailure(int? ItemId, string Reason);

        // Pure JSON-parsing core of GetAllDocumentsAsync, pulled out so it can be exercised
        // directly against recorded/synthetic SharePoint responses without a live HTTP call
        // (there is no mocking harness for SharePointClient in this codebase).
        //
        // A live response from this environment returns Id and FSObjType as JSON Numbers (not
        // Strings) on at least some pages, which made the previous unconditional GetString() calls
        // throw InvalidOperationException ("... requires String but target is Number") and abort
        // enumeration entirely. Every numeric-capable property is now read via a ValueKind check
        // first. A row that still cannot be parsed (e.g. missing/malformed File object) no longer
        // throws and aborts the whole page -- it is recorded in ParseFailures and skipped, so one
        // bad row does not hide the other 23 real documents. The caller (GetAllDocumentsAsync /
        // RunFullCrawlCycleAsync) still fails the cycle closed -- no checkpoint save, no
        // stale-point pruning -- whenever ParseFailures is non-empty, so this remains equivalent
        // to the previous throw-based safeguard (Section 5 "Do not silently swallow document
        // parsing errors") without being all-or-nothing for the entire page.
        //
        // A missing/malformed 'd' root is still a response-level failure (not a single bad row)
        // and continues to throw SharePointEnumerationException.
        public static (List<SpFileInfo> Files, string? NextUrl, List<DocumentParseFailure> ParseFailures) ParseDocumentsPage(JsonDocument doc)
        {
            var list = new List<SpFileInfo>();
            var failures = new List<DocumentParseFailure>();
            var root = doc.RootElement;

            if (!root.TryGetProperty("d", out var d))
                throw new SharePointEnumerationException("SharePoint document enumeration response did not contain the expected 'd' root property.");

            if (d.TryGetProperty("results", out var results))
            {
                foreach (var item in results.EnumerateArray())
                {
                    int? itemId = null;
                    if (item.TryGetProperty("Id", out var idProp) && idProp.ValueKind == JsonValueKind.Number)
                    {
                        if (idProp.TryGetInt32(out var idVal)) itemId = idVal;
                        else if (idProp.TryGetInt64(out var idVal64) && idVal64 >= int.MinValue && idVal64 <= int.MaxValue) itemId = (int)idVal64;
                    }
                    else if (item.TryGetProperty("Id", out idProp) && idProp.ValueKind == JsonValueKind.String
                             && int.TryParse(idProp.GetString(), out var idValStr))
                    {
                        itemId = idValStr;
                    }

                    // FSObjType has been observed as both JSON Number 1 and String "1" depending on
                    // the response; treat either as a folder row to skip.
                    bool isFolder = false;
                    if (item.TryGetProperty("FSObjType", out var fsoProp))
                    {
                        if (fsoProp.ValueKind == JsonValueKind.Number && fsoProp.TryGetInt32(out var fsoNum))
                            isFolder = fsoNum == 1;
                        else if (fsoProp.ValueKind == JsonValueKind.String)
                            isFolder = fsoProp.GetString() == "1";
                    }
                    if (isFolder) continue;

                    // A non-folder row is expected to always carry an expanded File object; a
                    // missing one indicates a malformed/unexpected response, not something safe
                    // to skip silently.
                    if (!item.TryGetProperty("File", out var fileProp) || fileProp.ValueKind != JsonValueKind.Object)
                    {
                        failures.Add(new DocumentParseFailure(itemId, "missing expanded File object"));
                        continue;
                    }

                    if (!fileProp.TryGetProperty("Name", out var nameProp) || nameProp.ValueKind != JsonValueKind.String
                        || !fileProp.TryGetProperty("ServerRelativeUrl", out var urlProp) || urlProp.ValueKind != JsonValueKind.String)
                    {
                        failures.Add(new DocumentParseFailure(itemId, "File object missing Name or ServerRelativeUrl string"));
                        continue;
                    }

                    var name = nameProp.GetString() ?? "";
                    var path = urlProp.GetString() ?? "";

                    if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(path))
                    {
                        failures.Add(new DocumentParseFailure(itemId, "empty filename or path"));
                        continue;
                    }

                    string? uniqueId = item.TryGetProperty("GUID", out var guidProp) && guidProp.ValueKind == JsonValueKind.String
                        ? guidProp.GetString()
                        : null;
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

            return (list, next, failures);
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
