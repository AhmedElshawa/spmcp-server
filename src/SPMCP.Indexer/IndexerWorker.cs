using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Qdrant.Client;
using Qdrant.Client.Grpc;
using SPMCP.Indexer;
using System.Text;

public class IndexerWorker : BackgroundService
{
    private readonly SharePointService _sp;
    private readonly BertEngine _bert;
    private readonly ILogger<IndexerWorker> _log;
    private readonly QdrantClient _qdrant;
    private readonly string _libraryName;
    private readonly SharePointOptions _opt;
    private readonly IHostApplicationLifetime _lifetime;
    private const string COLLECTION = "sharepoint_docs";

    public IndexerWorker(SharePointService sp, BertEngine bert, IConfiguration config, IOptions<SharePointOptions> opt, IHostApplicationLifetime lifetime, ILogger<IndexerWorker> log)
    {
        _sp = sp;
        _bert = bert;
        _log = log;
        _opt = opt.Value;
        _lifetime = lifetime;
        _libraryName = config["SP:LibraryName"] ?? "Documents";

        var qHost = config["Qdrant:Host"] ?? "localhost";
        var qPort = int.Parse(config["Qdrant:Port"] ?? "6334");
        _qdrant = new QdrantClient(host: qHost, port: qPort);
    }

    // Stage 6 safety guard: refuse to start if the crawl root overlaps the secured (never-to-be-indexed) site.
    // Static + pure so it is unit-testable without constructing the whole worker (which needs a live BertEngine).
    public static bool CrawlRootOverlapsSecureSite(string? siteUrl, string? secureSiteUrl)
    {
        var site = siteUrl?.TrimEnd('/') ?? "";
        var secure = secureSiteUrl?.TrimEnd('/') ?? "";
        if (string.IsNullOrEmpty(secure)) return false;

        var siteRoot = site + "/";
        var secureRoot = secure + "/";
        return siteRoot.StartsWith(secureRoot, StringComparison.OrdinalIgnoreCase)
            || secureRoot.StartsWith(siteRoot, StringComparison.OrdinalIgnoreCase);
    }

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        if (CrawlRootOverlapsSecureSite(_opt.SiteUrl, _opt.SecureSiteUrl))
        {
            _log.LogCritical("Indexer refuses to start: SiteUrl overlaps SecureSiteUrl");
            _lifetime.StopApplication();
            return;
        }
        _log.LogInformation("Crawl root: {SiteUrl}; excluded: {SecureSiteUrl}", _opt.SiteUrl, _opt.SecureSiteUrl);

        _log.LogInformation("🚀 Indexer Service Started.");

        // 1. Create Qdrant Collection if missing
        await InitDatabase();

        while (!stoppingToken.IsCancellationRequested)
        {
            try
            {
                _log.LogInformation("🔄 Starting Sync Cycle...");

                // 2. Get Files from SharePoint
                var files = await _sp.GetAllDocumentsAsync(_libraryName, stoppingToken);
                _log.LogInformation($"📂 Found {files.Count} files in library.");

                foreach (var file in files)
                {
                    if (stoppingToken.IsCancellationRequested) break;

                    try
                    {
                        _log.LogInformation($"📄 Processing: {file.Title}");

                        // 3. Download Content
                        var text = await _sp.DownloadTextAsync(file.ServerRelativeUrl, null, stoppingToken);
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        var points = new List<PointStruct>();
                        int chunkId = 0;

                        // 4. Chunk & Embed (Same logic as MCP)
                        foreach (var chunk in Chunk(text, 1000)) // 1000 chars per chunk
                        {
                            var vector = _bert.GenerateEmbedding(chunk);

                            // Create Unique ID for this chunk
                            var idStr = $"{file.ServerRelativeUrl}_{chunkId}";
                            var pointId = (ulong)idStr.GetHashCode(); // Simple Hash ID

                            // 5. Save to Qdrant
                            var point = new PointStruct
                            {
                                Id = pointId,
                                Vectors = vector,
                                Payload = {
                                    ["filename"] = file.Title,
                                    ["url"] = file.ServerRelativeUrl,
                                    ["content"] = chunk
                                }
                            };
                            points.Add(point);
                            chunkId++;
                        }

                        if (points.Any())
                        {
                            await _qdrant.UpsertAsync(COLLECTION, points, cancellationToken: stoppingToken);
                            _log.LogInformation($"   ✅ Indexed {points.Count} chunks.");
                        }
                    }
                    catch (Exception ex) { _log.LogError($"   ❌ Failed: {ex.Message}"); }
                }

                _log.LogInformation("💤 Cycle complete. Sleeping for 1 hour.");
            }
            catch (Exception ex)
            {
                _log.LogError($"🔥 Critical Indexer Error: {ex.Message}");
            }

            await Task.Delay(TimeSpan.FromHours(1), stoppingToken);
        }
    }

    private async Task InitDatabase()
    {
        try
        {
            var collections = await _qdrant.ListCollectionsAsync();
            if (!collections.Contains(COLLECTION))
            {
                _log.LogInformation($"Creating collection '{COLLECTION}'...");
                await _qdrant.CreateCollectionAsync(COLLECTION, new VectorParams { Size = 768, Distance = Distance.Cosine });
            }
        }
        catch (Exception ex) { _log.LogError($"Qdrant Init Failed: {ex.Message}"); }
    }

    private IEnumerable<string> Chunk(string text, int maxChars)
    {
        if (string.IsNullOrWhiteSpace(text)) yield break;
        // Structure-Aware Chunking (Same as MCP)
        var sections = text.Replace("\r", "").Split(new[] { "\n## " }, StringSplitOptions.RemoveEmptyEntries);
        foreach (var rawSec in sections)
        {
            string sec = rawSec.StartsWith("##") ? rawSec : "## " + rawSec;
            if (sec.Length <= maxChars) { yield return sec.Trim(); continue; }
            int start = 0;
            while (start < sec.Length)
            {
                int length = Math.Min(maxChars, sec.Length - start);
                yield return sec.Substring(start, length).Trim();
                if (start + length >= sec.Length) break;
                start = Math.Max(start + length - 200, start + 1);
            }
        }
    }
}