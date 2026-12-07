using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Qdrant.Client;
using Qdrant.Client.Grpc;
using SPMCP.Indexer;
using SPMCP.Indexer.ChangeTracking;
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
    private readonly CheckpointStore _checkpointStore;
    private readonly bool _incrementalEnabled;
    private const string COLLECTION = "sharepoint_docs";
    private const string ChunkCountField = "chunk_count";
    private string? _listId;

    public IndexerWorker(SharePointService sp, BertEngine bert, IConfiguration config, IOptions<SharePointOptions> opt, IHostApplicationLifetime lifetime, CheckpointStore checkpointStore, ILogger<IndexerWorker> log)
    {
        _sp = sp;
        _bert = bert;
        _log = log;
        _opt = opt.Value;
        _lifetime = lifetime;
        _checkpointStore = checkpointStore;
        _incrementalEnabled = _opt.IncrementalCrawlEnabled;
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

    // Stage 6 safety guard: refuse to start if the crawl root is the secured (never-to-be-indexed)
    // site, or is nested inside it. All SharePoint REST calls in this client (SharePointClient.cs)
    // are relative to SiteUrl's own "_api/web" and never cross into a different site/web, so a
    // SecureSiteUrl that is a *subsite of* SiteUrl can never actually be reached by the crawler --
    // only SiteUrl being equal to, or inside, SecureSiteUrl is an actual risk. That asymmetric check
    // is intentional; do not restore the symmetric (bidirectional) check that used to reject the
    // normal "root site collection + secured subsite" topology as a false positive.
    // Static + pure so it is unit-testable without constructing the whole worker (which needs a live BertEngine).
    public static bool CrawlRootOverlapsSecureSite(string? siteUrl, string? secureSiteUrl)
    {
        var site = siteUrl?.TrimEnd('/') ?? "";
        var secure = secureSiteUrl?.TrimEnd('/') ?? "";
        if (string.IsNullOrEmpty(secure)) return false;

        var siteRoot = site + "/";
        var secureRoot = secure + "/";
        return siteRoot.StartsWith(secureRoot, StringComparison.OrdinalIgnoreCase);
    }

    // Filter matching every Qdrant point for one document URL, regardless of run_id or
    // chunk_index. Static + pure so it is unit-testable without constructing the whole worker.
    public static Filter DocumentUrlFilter(string url) =>
        new Filter { Must = { Conditions.MatchKeyword("url", url) } };

    // Filter matching only the now-orphaned high-index chunks of a document that shrank: every
    // point for this URL whose chunk_index is at or beyond the document's new chunk count.
    // Static + pure so it is unit-testable without constructing the whole worker.
    public static Filter ExcessChunkFilter(string url, int newChunkCount) =>
        new Filter
        {
            Must =
            {
                Conditions.MatchKeyword("url", url),
                Conditions.Range("chunk_index", new Qdrant.Client.Grpc.Range { Gte = newChunkCount })
            }
        };

    public enum ChangeAction { Index, Delete, RenameThenIndex, Skip }

    public sealed record ClassifiedChange(ChangeAction Action, int ItemId, string? OldUrl, string? NewUrl, string? Title);

    // Pure classification: combines one change-log row with what the checkpoint previously knew
    // about that item (its last known URL) to decide what Qdrant/SharePoint action is needed.
    // Identity-based (item ID + previously recorded URL), not dependent on which exact
    // SP.ChangeType string SharePoint reported -- renames/moves were not independently
    // live-validated, so detecting them via "URL changed under a known item ID" is more robust
    // than trusting a specific ChangeType value. No I/O; static + pure so it is unit-testable
    // without constructing the whole worker.
    public static ClassifiedChange ClassifyChange(SpChangeRow row, IReadOnlyDictionary<int, string> previousItemUrls)
    {
        if (row.IsFolder) return new ClassifiedChange(ChangeAction.Skip, row.ItemId, null, null, null);

        previousItemUrls.TryGetValue(row.ItemId, out var previousUrl);

        switch (row.ChangeType)
        {
            case SpChangeType.Delete:
                return previousUrl != null
                    ? new ClassifiedChange(ChangeAction.Delete, row.ItemId, previousUrl, null, null)
                    // Deletion of an item we never indexed (e.g. an unsupported file type that was
                    // skipped, or a document already absent from the checkpoint map) -- nothing to
                    // remove.
                    : new ClassifiedChange(ChangeAction.Skip, row.ItemId, null, null, null);

            case SpChangeType.Add:
            case SpChangeType.Update:
            case SpChangeType.SystemUpdate:
            case SpChangeType.Rename:
            case SpChangeType.Move:
            case SpChangeType.Unknown:
                // Canonicalize here, at the boundary where a raw change row becomes a document
                // identity: ows_FileRef arrives without a leading slash ("Documents/x.docx"),
                // unlike the already-canonical previousUrl recorded from a prior full crawl or
                // successful incremental apply ("/Documents/x.docx"). Comparing the raw value
                // against previousUrl both broke GetFileByServerRelativeUrl downloads (HTTP 400)
                // and spuriously classified every unchanged document as a rename (the
                // OrdinalIgnoreCase comparison never matched the differently-shaped previousUrl).
                var newUrl = SharePointService.NormalizeServerRelativePath(row.FileRef);
                if (newUrl == null)
                    // No row data, or a malformed/traversal/host-bearing path that cannot safely
                    // be trusted as a document identity -- skip rather than guess or act on it.
                    return new ClassifiedChange(ChangeAction.Skip, row.ItemId, previousUrl, null, row.FileLeafRef);

                if (previousUrl != null && !string.Equals(previousUrl, newUrl, StringComparison.OrdinalIgnoreCase))
                    return new ClassifiedChange(ChangeAction.RenameThenIndex, row.ItemId, previousUrl, newUrl, row.FileLeafRef);

                return new ClassifiedChange(ChangeAction.Index, row.ItemId, previousUrl, newUrl, row.FileLeafRef);

            default:
                return new ClassifiedChange(ChangeAction.Skip, row.ItemId, previousUrl, null, null);
        }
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
        _log.LogInformation("🚀 Indexer Service Started. incremental_crawl_enabled={Enabled}", _incrementalEnabled);

        if (_incrementalEnabled)
        {
            try
            {
                _checkpointStore.AcquireExclusiveLock();
            }
            catch (Exception ex)
            {
                _log.LogCritical(ex, "Failed to acquire the checkpoint lock; refusing to start so a second instance can never advance the same checkpoint concurrently.");
                _lifetime.StopApplication();
                return;
            }
        }

        // 1. Create Qdrant Collection if missing
        await InitDatabase();

        while (!stoppingToken.IsCancellationRequested)
        {
            var cycleStart = DateTime.UtcNow;
            try
            {
                await RunCycleAsync(stoppingToken);
            }
            catch (OperationCanceledException) when (stoppingToken.IsCancellationRequested)
            {
                break;
            }
            catch (Exception ex)
            {
                _log.LogError(ex, "🔥 Unhandled error in crawl cycle: {Message}", ex.Message);
            }

            _log.LogInformation("💤 Cycle complete in {DurationMs}ms. Sleeping for 1 hour.", (DateTime.UtcNow - cycleStart).TotalMilliseconds);
            await Task.Delay(TimeSpan.FromHours(1), stoppingToken);
        }
    }

    // Resolves and caches the library's list GUID. A failure here means neither crawl mode can
    // safely proceed this cycle (incremental needs it to validate/key the checkpoint; full crawl
    // needs it to capture a start token for reconciliation), so the cycle is skipped entirely
    // rather than falling back to some partial behavior.
    private async Task<string?> ResolveListIdAsync(CancellationToken ct)
    {
        if (_listId != null) return _listId;
        try
        {
            _listId = await _sp.GetListIdAsync(_libraryName, ct);
            _log.LogInformation("Resolved library '{Library}' to list GUID {ListId}.", _libraryName, _listId);
            return _listId;
        }
        catch (Exception ex)
        {
            _log.LogError(ex, "Failed to resolve list GUID for library '{Library}'; skipping this cycle.", _libraryName);
            return null;
        }
    }

    private async Task RunCycleAsync(CancellationToken ct)
    {
        var listId = await ResolveListIdAsync(ct);
        if (listId == null)
        {
            _log.LogWarning("crawl_mode=skipped reason=list_id_unresolved");
            return;
        }

        IndexerCheckpoint? checkpoint = _incrementalEnabled ? _checkpointStore.Load(listId, _log) : null;

        if (checkpoint == null)
        {
            await RunFullCrawlCycleAsync(listId, ct);
        }
        else
        {
            await RunIncrementalCycleAsync(listId, checkpoint, ct);
        }
    }

    // Full crawl: enumerate every document in the library (preserving the exact extraction/
    // chunking/embedding/upsert behavior of the original unconditional hourly crawl), then prune
    // stale points via the existing run_id mechanism only after confirming the crawl completed
    // without a single per-document or whole-cycle failure (Section 6 "a partial crawl must never
    // trigger collection-wide stale-point deletion"). When incremental crawling is enabled, also
    // captures a start token before enumeration and reconciles any changes that happened in
    // SharePoint while the crawl was running, before persisting the initial checkpoint.
    private async Task RunFullCrawlCycleAsync(string listId, CancellationToken ct)
    {
        var runId = Guid.NewGuid();
        bool cycleFailed = false;
        var itemUrls = new Dictionary<int, string>();
        int added = 0, unsupported = 0, chunksIndexed = 0, excludedSecure = 0;

        string? startToken = null;
        if (_incrementalEnabled)
        {
            try
            {
                // Captured BEFORE enumeration so edits made WHILE the full crawl runs can be
                // reconciled afterward instead of silently missed. Rows from this call are
                // intentionally discarded -- only its LastChangeToken is used; the CAML
                // enumeration below is authoritative for populating the index itself.
                var startSnapshot = await _sp.GetChangesSinceAsync(listId, null, ct);
                startToken = startSnapshot.LastChangeToken;
            }
            catch (Exception ex)
            {
                _log.LogWarning(ex, "Could not capture a starting change token before the full crawl; the post-crawl reconciliation pass will be skipped this cycle.");
            }
        }

        try
        {
            _log.LogInformation("crawl_mode=Full run_id={RunId}", runId);

            var (files, excludedCount, parseFailedCount) = await _sp.GetAllDocumentsAsync(_libraryName, ct, _opt.SecureSiteUrl);
            excludedSecure = excludedCount;
            if (parseFailedCount > 0)
            {
                // One or more rows could not be parsed (Section 5 "Do not silently swallow
                // document parsing errors"): fail this cycle closed, same as the pre-existing
                // exception-based safeguard below -- no checkpoint save, no stale-point pruning.
                cycleFailed = true;
                _log.LogWarning("documents_parse_failed={Count} crawl_mode=Full run_id={RunId} one or more SharePoint item rows could not be parsed; this cycle will not advance the checkpoint or prune stale points.", parseFailedCount, runId);
            }
            _log.LogInformation("📂 Found {Count} files in library.", files.Count);

            foreach (var file in files)
            {
                if (ct.IsCancellationRequested) break;
                try
                {
                    var chunks = await ProcessDocumentAsync(file.Title, file.ServerRelativeUrl, runId, ct);
                    if (chunks > 0) { added++; chunksIndexed += chunks; } else { unsupported++; }
                    if (file.ItemId is int id) itemUrls[id] = file.ServerRelativeUrl;
                }
                catch (Exception ex) { _log.LogError(ex, "   ❌ Failed: {Message}", ex.Message); }
            }
        }
        catch (Exception ex)
        {
            cycleFailed = true;
            _log.LogError(ex, "🔥 Critical Indexer Error (full crawl): {Message}", ex.Message);
        }

        if (cycleFailed)
        {
            _log.LogWarning("checkpoint_status=not_saved reason=full_crawl_incomplete crawl_mode=Full run_id={RunId}", runId);
            return;
        }

        await DeleteStalePointsAsync(runId, ct);

        _log.LogInformation(
            "crawl_mode=Full documents_added={Added} documents_unsupported_or_empty={Unsupported} documents_excluded_secure={ExcludedSecure} embeddings_generated={Embeddings} qdrant_points_upserted={Points}",
            added, unsupported, excludedSecure, chunksIndexed, chunksIndexed);

        if (!_incrementalEnabled) return;

        // Reconcile any changes that happened in SharePoint while the full crawl above was
        // running, using the token captured before enumeration started.
        var finalToken = startToken;
        if (startToken != null)
        {
            try
            {
                var reconcile = await _sp.GetChangesSinceAsync(listId, startToken, ct);
                if (!reconcile.TokenInvalid)
                {
                    await ApplyIncrementalChangesAsync(reconcile.Rows, itemUrls, ct);
                    finalToken = reconcile.LastChangeToken ?? startToken;
                }
            }
            catch (Exception ex)
            {
                _log.LogWarning(ex, "Post-full-crawl reconciliation pass failed; the checkpoint will still be saved using the pre-crawl start token, so the next incremental cycle will pick up any changes missed here.");
            }
        }

        if (finalToken == null)
        {
            _log.LogWarning("checkpoint_status=save_failed reason=no_change_token_available; the next cycle will perform another full crawl.");
            return;
        }

        _checkpointStore.Save(new IndexerCheckpoint
        {
            Version = 1,
            ListId = listId,
            ListTitle = _libraryName,
            ChangeToken = finalToken,
            LastSuccessfulCycleUtc = DateTime.UtcNow,
            ItemUrls = itemUrls
        });
        _log.LogInformation("checkpoint_status=saved new_checkpoint={Token}", finalToken);
    }

    // Incremental crawl: read changes since the checkpoint, classify and deduplicate them, process
    // only the affected documents, and advance the checkpoint only if every row in this batch
    // processed without error (Section 7/8: a partial batch must never advance past an unprocessed
    // change). Never runs the collection-wide run_id stale-point sweep -- Qdrant mutations here are
    // always document-scoped (see ApplyIncrementalChangesAsync).
    private async Task RunIncrementalCycleAsync(string listId, IndexerCheckpoint checkpoint, CancellationToken ct)
    {
        ChangeQueryResult result;
        try
        {
            result = await _sp.GetChangesSinceAsync(listId, checkpoint.ChangeToken, ct);
        }
        catch (SharePointChangeTrackingException ex)
        {
            // Section 9: only a confirmed invalid/expired token may trigger full reconciliation.
            // Every other failure kind (auth, authorization, timeout, throttling, 5xx, malformed
            // response) is transient: the checkpoint is left untouched and this cycle is retried,
            // unchanged, on the next loop iteration.
            if (ex.FailureKind == SpChangeTrackingFailureKind.InvalidToken)
            {
                _log.LogWarning(ex, "reconciliation_triggered=true reason=invalid_token; falling back to a full crawl this cycle.");
                await RunFullCrawlCycleAsync(listId, ct);
                return;
            }

            _log.LogWarning(ex, "crawl_mode=Incremental failed_kind={FailureKind}; preserving existing checkpoint and retrying next cycle.", ex.FailureKind);
            return;
        }

        if (result.TokenInvalid)
        {
            _log.LogWarning("reconciliation_triggered=true reason=invalid_token; falling back to a full crawl this cycle.");
            await RunFullCrawlCycleAsync(listId, ct);
            return;
        }

        if (result.Rows.Count == 0)
        {
            _log.LogInformation(
                "crawl_mode=Incremental documents_unchanged=all previous_checkpoint={Previous} new_checkpoint={New}",
                checkpoint.ChangeToken, result.LastChangeToken);

            if (result.LastChangeToken != null && result.LastChangeToken != checkpoint.ChangeToken)
            {
                checkpoint.ChangeToken = result.LastChangeToken;
                checkpoint.LastSuccessfulCycleUtc = DateTime.UtcNow;
                _checkpointStore.Save(checkpoint);
            }
            return;
        }

        var (added, modified, deleted, renamed, skipped, excludedSecure, hadFailures) = await ApplyIncrementalChangesAsync(result.Rows, checkpoint.ItemUrls, ct);

        _log.LogInformation(
            "crawl_mode=Incremental documents_added={Added} documents_modified={Modified} documents_deleted={Deleted} documents_renamed_or_moved={Renamed} documents_skipped={Skipped} documents_excluded_secure={ExcludedSecure} previous_checkpoint={Previous} new_checkpoint={New}",
            added, modified, deleted, renamed, skipped, excludedSecure, checkpoint.ChangeToken, result.LastChangeToken);

        if (hadFailures)
        {
            _log.LogWarning("checkpoint_status=not_saved reason=one_or_more_documents_failed; the same change set will be retried next cycle.");
            return;
        }

        checkpoint.ChangeToken = result.LastChangeToken ?? checkpoint.ChangeToken;
        checkpoint.LastSuccessfulCycleUtc = DateTime.UtcNow;
        _checkpointStore.Save(checkpoint);
        _log.LogInformation("checkpoint_status=saved new_checkpoint={Token}", checkpoint.ChangeToken);
    }

    // Applies one deduplicated batch of change rows against Qdrant/SharePoint, mutating itemUrls
    // in place as each item is successfully processed. A per-row try/catch means one failing
    // document does not prevent the rest of the batch from being processed; hadFailures signals
    // the caller to withhold the checkpoint advance so the whole batch (including any row that did
    // succeed) is safely retried next cycle -- safe because point IDs are content-independent, so
    // redoing an already-applied Add/Modify/Delete/Rename is always an idempotent no-op.
    //
    // Index/RenameThenIndex targets are additionally checked against SecureSiteUrl here (the same
    // per-document, path-based safeguard as GetAllDocumentsAsync) before any download/embed/upsert
    // happens -- a renamed/moved document can arrive at a path the full crawl never saw.
    private async Task<(int Added, int Modified, int Deleted, int Renamed, int Skipped, int ExcludedSecure, bool HadFailures)> ApplyIncrementalChangesAsync(
        IReadOnlyList<SpChangeRow> rows, Dictionary<int, string> itemUrls, CancellationToken ct)
    {
        int added = 0, modified = 0, deleted = 0, renamed = 0, skipped = 0, excludedSecure = 0;
        bool hadFailures = false;

        // Deduplicate: the same item ID appearing more than once in one response collapses to a
        // single action (last entry wins), so one document is never processed twice in one cycle.
        var byItem = new Dictionary<int, SpChangeRow>();
        foreach (var row in rows) byItem[row.ItemId] = row;

        foreach (var row in byItem.Values)
        {
            if (ct.IsCancellationRequested) break;
            try
            {
                var classified = ClassifyChange(row, itemUrls);
                switch (classified.Action)
                {
                    case ChangeAction.Skip:
                        skipped++;
                        if (row.ChangeType == SpChangeType.Delete && classified.OldUrl == null)
                            _log.LogInformation("Deletion reported for item {ItemId} but it was never recorded in the checkpoint; nothing to remove.", row.ItemId);
                        break;

                    case ChangeAction.Delete:
                        await DeleteDocumentPointsAsync(classified.OldUrl!, ct);
                        itemUrls.Remove(row.ItemId);
                        deleted++;
                        break;

                    case ChangeAction.RenameThenIndex:
                        await DeleteDocumentPointsAsync(classified.OldUrl!, ct);
                        if (SharePointService.IsUnderSecurePath(classified.NewUrl, _opt.SecureSiteUrl))
                        {
                            itemUrls.Remove(row.ItemId);
                            excludedSecure++;
                            _log.LogWarning("Skipping rename/move target under secured site path, excluded from crawl: {Path}", classified.NewUrl);
                            break;
                        }
                        await ProcessDocumentAsync(classified.Title ?? row.FileLeafRef ?? "", classified.NewUrl!, Guid.NewGuid(), ct);
                        itemUrls[row.ItemId] = classified.NewUrl!;
                        renamed++;
                        break;

                    case ChangeAction.Index:
                        if (SharePointService.IsUnderSecurePath(classified.NewUrl, _opt.SecureSiteUrl))
                        {
                            excludedSecure++;
                            _log.LogWarning("Skipping document under secured site path, excluded from crawl: {Path}", classified.NewUrl);
                            break;
                        }
                        await ProcessDocumentAsync(classified.Title ?? row.FileLeafRef ?? "", classified.NewUrl!, Guid.NewGuid(), ct);
                        if (classified.OldUrl == null) added++; else modified++;
                        itemUrls[row.ItemId] = classified.NewUrl!;
                        break;
                }
            }
            catch (Exception ex)
            {
                hadFailures = true;
                _log.LogError(ex, "   ❌ Incremental processing failed for item {ItemId}: {Message}", row.ItemId, ex.Message);
            }
        }

        return (added, modified, deleted, renamed, skipped, excludedSecure, hadFailures);
    }

    // Shared single-document pipeline: download, extract, chunk, embed, upsert. Preserves the
    // original full-crawl extraction/chunking/embedding/point-ID behavior exactly; used by both the
    // full crawl and incremental Add/Modify/Rename processing. Returns the number of chunks
    // indexed (0 if the document was blank or extraction returned nothing -- not a failure, the
    // caller should not count it as added/modified). Also writes the additive "chunk_count"
    // payload field and cleans up now-orphaned high-index chunks if the document became shorter
    // than a previous version.
    private async Task<int> ProcessDocumentAsync(string title, string serverRelativeUrl, Guid runId, CancellationToken ct)
    {
        _log.LogInformation("📄 Processing: {Title}", title);

        var text = await _sp.DownloadTextAsync(serverRelativeUrl, null, ct);
        if (string.IsNullOrWhiteSpace(text))
        {
            await DeleteExcessChunksIfShorterAsync(serverRelativeUrl, 0, ct);
            return 0;
        }

        var chunkTexts = Chunk(text, 1000).ToList(); // 1000 chars per chunk
        var points = new List<PointStruct>();
        var indexedUtc = DateTime.UtcNow.ToString("O");
        int chunkId = 0;

        foreach (var chunk in chunkTexts)
        {
            // embed_version 2: embed the title-prefixed text; payload.content keeps the bare chunk.
            var embedText = BuildEmbedText(title, chunk);
            var vector = _bert.GenerateEmbedding(embedText);

            // Stable per-chunk ID: a rerun upserts over the same points instead of duplicating.
            var pointId = ComputePointId(serverRelativeUrl, chunkId);

            var point = new PointStruct
            {
                Id = pointId,
                Vectors = vector,
                Payload = {
                    ["filename"] = title,
                    ["url"] = serverRelativeUrl,
                    ["content"] = chunk,
                    ["run_id"] = runId.ToString(),
                    ["chunk_index"] = chunkId,
                    [ChunkCountField] = chunkTexts.Count,
                    ["indexed_utc"] = indexedUtc,
                    ["embed_version"] = EmbedVersion
                }
            };
            points.Add(point);
            chunkId++;
        }

        if (points.Count > 0)
        {
            await _qdrant.UpsertAsync(COLLECTION, points, cancellationToken: ct);
            await DeleteExcessChunksIfShorterAsync(serverRelativeUrl, points.Count, ct);
            _log.LogInformation("   ✅ Indexed {Count} chunks.", points.Count);
        }

        return points.Count;
    }

    // Compares the newly upserted chunk count against any previously indexed chunk's chunk_count
    // payload for this URL and deletes now-orphaned high-index chunks if the document became
    // shorter. If no existing chunk_count payload is found (a document never indexed before, or
    // points written prior to this feature), no delta is known -- nothing is deleted rather than
    // guessing.
    private async Task DeleteExcessChunksIfShorterAsync(string url, int newChunkCount, CancellationToken ct)
    {
        try
        {
            var scroll = await _qdrant.ScrollAsync(COLLECTION, DocumentUrlFilter(url), limit: 1, payloadSelector: true, cancellationToken: ct);

            var existingMax = -1;
            foreach (var p in scroll.Result)
            {
                if (p.Payload.TryGetValue(ChunkCountField, out var v) && v.HasIntegerValue)
                    existingMax = Math.Max(existingMax, (int)v.IntegerValue);
            }

            if (existingMax > newChunkCount)
            {
                await _qdrant.DeleteAsync(COLLECTION, ExcessChunkFilter(url, newChunkCount), cancellationToken: ct);
                _log.LogInformation("🧹 Removed excess chunk(s) {From}..{To} for shortened document {Url}.", newChunkCount, existingMax - 1, url);
            }
        }
        catch (Exception ex)
        {
            _log.LogWarning(ex, "Could not check/clean up excess chunks for {Url}; leaving any orphaned chunks in place.", url);
        }
    }

    private async Task DeleteDocumentPointsAsync(string url, CancellationToken ct)
    {
        await _qdrant.DeleteAsync(COLLECTION, DocumentUrlFilter(url), cancellationToken: ct);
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