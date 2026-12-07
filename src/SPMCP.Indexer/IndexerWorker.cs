using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Qdrant.Client;
using Qdrant.Client.Grpc;
using SPMCP.Indexer;
using System.Security.Cryptography;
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

    // Stable per-chunk point ID: deterministic Guid derived from an MD5 hash of the SharePoint
    // relative URL plus chunk index, so a rerun upserts over the same IDs instead of duplicating.
    // Static + pure so it is unit-testable without constructing the whole worker.
    public static Guid ComputePointId(string serverRelativeUrl, int chunkIndex)
    {
        var input = $"{serverRelativeUrl}#{chunkIndex}";
        var hash = MD5.HashData(Encoding.UTF8.GetBytes(input));
        return new Guid(hash);
    }

    // embed_version 2: the text actually embedded is prefixed with the file's name (without
    // extension) so a chunk's vector carries document-identity signal, not just its own content.
    // payload.content (see below) still stores the bare chunk, unaffected by this prefix.
    // Static + pure so it is unit-testable without constructing the whole worker.
    public static string BuildEmbedText(string fileTitle, string chunk)
    {
        var stem = Path.GetFileNameWithoutExtension(fileTitle ?? string.Empty);
        return $"{stem}\n{chunk}";
    }

    private const int EmbedVersion = 2;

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
        if (string.IsNullOrWhiteSpace(_opt.SecureSiteUrl))
        {
            _log.LogWarning("SecureSiteUrl not configured; overlap guard is disabled");
        }
        _log.LogInformation("Crawl root: {SiteUrl}; excluded: {SecureSiteUrl}", _opt.SiteUrl, _opt.SecureSiteUrl);

        _log.LogInformation("🚀 Indexer Service Started.");

        // 1. Create Qdrant Collection if missing
        await InitDatabase();

        while (!stoppingToken.IsCancellationRequested)
        {
            var runId = Guid.NewGuid();
            bool cycleFailed = false;

            try
            {
                _log.LogInformation("🔄 Starting Sync Cycle... run_id={RunId}", runId);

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
                        var indexedUtc = DateTime.UtcNow.ToString("O");

                        // 4. Chunk & Embed (Same logic as MCP)
                        foreach (var chunk in Chunk(text, 1000)) // 1000 chars per chunk
                        {
                            // embed_version 2: embed the title-prefixed text; payload.content keeps the bare chunk.
                            var embedText = BuildEmbedText(file.Title, chunk);
                            var vector = _bert.GenerateEmbedding(embedText);

                            // Stable per-chunk ID: a rerun upserts over the same points instead of duplicating.
                            var pointId = ComputePointId(file.ServerRelativeUrl, chunkId);

                            // 5. Save to Qdrant
                            var point = new PointStruct
                            {
                                Id = pointId,
                                Vectors = vector,
                                Payload = {
                                    ["filename"] = file.Title,
                                    ["url"] = file.ServerRelativeUrl,
                                    ["content"] = chunk,
                                    ["run_id"] = runId.ToString(),
                                    ["chunk_index"] = chunkId,
                                    ["indexed_utc"] = indexedUtc,
                                    ["embed_version"] = EmbedVersion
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
                cycleFailed = true;
                _log.LogError($"🔥 Critical Indexer Error: {ex.Message}");
            }

            if (!cycleFailed)
            {
                await DeleteStalePointsAsync(runId, stoppingToken);
            }
            else
            {
                _log.LogWarning("Cycle {RunId} had a whole-cycle exception; retaining stale points (no delete).", runId);
            }

            await Task.Delay(TimeSpan.FromHours(1), stoppingToken);
        }
    }

    // Payload field used for both stale-point cleanup filters below. Extracted as a static method
    // (not a constant string literal repeated per-call) so filter construction is centrally testable.
    private const string RunIdField = "run_id";

    // Points written before run_id existed (pre stage-9c) have no run_id at all; this filter finds them.
    // Static + pure so it is unit-testable without constructing the whole worker.
    public static Filter LegacyCleanupFilter() =>
        new Filter { Must = { Conditions.IsEmpty(RunIdField) } };

    // Points left over from a prior crawl cycle: any run_id other than the one that just completed cleanly.
    // Static + pure so it is unit-testable without constructing the whole worker.
    public static Filter StaleCleanupFilter(Guid currentRunId) =>
        new Filter { MustNot = { Conditions.MatchKeyword(RunIdField, currentRunId.ToString()) } };

    // Removes points left over from prior runs, handling renamed/deleted/modified SharePoint files
    // whose old chunks would otherwise linger. Only called after a cycle with zero whole-cycle
    // exceptions, so a partial crawl never prunes points that a failed run simply didn't get to
    // re-index. The two cleanups are independent: a failure in one must not prevent the other.
    private async Task DeleteStalePointsAsync(Guid currentRunId, CancellationToken ct)
    {
        await DeleteLegacyPointsWithoutRunIdAsync(ct);
        await DeleteOtherRunPointsAsync(currentRunId, ct);
    }

    private async Task DeleteLegacyPointsWithoutRunIdAsync(CancellationToken ct)
    {
        try
        {
            var filter = LegacyCleanupFilter();
            var legacyCount = await _qdrant.CountAsync(COLLECTION, filter, cancellationToken: ct);
            if (legacyCount == 0)
            {
                _log.LogInformation("No legacy points without run_id to remove.");
                return;
            }

            await _qdrant.DeleteAsync(COLLECTION, filter, cancellationToken: ct);
            _log.LogInformation("🧹 Removed {Count} legacy point(s) with no run_id.", legacyCount);
        }
        catch (Exception ex)
        {
            _log.LogError(ex, "Failed to delete legacy points without run_id: {Message}", ex.Message);
        }
    }

    private async Task DeleteOtherRunPointsAsync(Guid currentRunId, CancellationToken ct)
    {
        try
        {
            var filter = StaleCleanupFilter(currentRunId);
            var staleCount = await _qdrant.CountAsync(COLLECTION, filter, cancellationToken: ct);
            if (staleCount == 0)
            {
                _log.LogInformation("No stale points to remove for run {RunId}.", currentRunId);
                return;
            }

            await _qdrant.DeleteAsync(COLLECTION, filter, cancellationToken: ct);
            _log.LogInformation("🧹 Removed {Count} stale point(s) not in run {RunId}.", staleCount, currentRunId);
        }
        catch (Exception ex)
        {
            _log.LogError(ex, "Failed to delete stale points for run {RunId}: {Message}", currentRunId, ex.Message);
        }
    }

    // Ensures a keyword payload index exists on run_id so the filters above are efficient at scale.
    // Called once per process from InitDatabase. Qdrant returns an error (not a no-op) when the index
    // already exists, so that specific case is treated as success instead of logged as a failure.
    private async Task EnsureRunIdPayloadIndexAsync()
    {
        try
        {
            await _qdrant.CreatePayloadIndexAsync(COLLECTION, RunIdField, PayloadSchemaType.Keyword);
            _log.LogInformation("Ensured payload index on '{Field}'.", RunIdField);
        }
        catch (Exception ex) when (ex.Message.Contains("already exists", StringComparison.OrdinalIgnoreCase))
        {
            _log.LogInformation("Payload index on '{Field}' already exists.", RunIdField);
        }
        catch (Exception ex)
        {
            _log.LogError(ex, "Failed to ensure payload index on '{Field}': {Message}", RunIdField, ex.Message);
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

        await EnsureRunIdPayloadIndexAsync();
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