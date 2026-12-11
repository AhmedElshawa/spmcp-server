# Incremental Crawling

This is a short summary of what incremental crawling is and how to turn it on. For the full
design rationale, SharePoint change-tracking API details, and implementation history, see
[INCREMENTAL_CRAWL_DESIGN.md](INCREMENTAL_CRAWL_DESIGN.md) (authoritative; §10 "Implementation
status" and §11 "Lab validation" are the sections to read first).

## What it is

By default, `SPMCP.Indexer` performs a **full crawl** every cycle: it enumerates every document
in the configured library, extracts text, embeds it, and upserts it into Qdrant, then prunes any
Qdrant points for documents that no longer exist. This is simple and safe but means every cycle
re-processes the entire library even if nothing changed.

With `SP:IncrementalCrawlEnabled` set to `true`, the indexer instead calls SharePoint's
`GetListItemChangesSinceToken` API with a persisted change token, so it only processes documents
that were added, modified, deleted, or renamed since the last successful cycle.

## How it is persisted

- The change token is stored by `CheckpointStore` at `SP:CheckpointPath` (default
  `C:\SPMCPData\indexer-checkpoint.json`), using an exclusive file lock and atomic writes.
- The checkpoint **only advances after a cycle completes successfully** — with zero document
  parse failures and zero download failures. A failed cycle leaves the previous checkpoint in
  place, so the next cycle retries the same change range rather than silently skipping it.
- Deleting the checkpoint file forces the next cycle to fall back to a full crawl.

## What changes it handles

- **Add** — a new document is extracted, embedded, and upserted.
- **Modify** — the document is re-extracted, re-embedded, and its Qdrant points are upserted over
  the existing ones (same deterministic point IDs).
- **Shrink** — if a modified document now has fewer chunks than before, the now-excess chunk
  points are explicitly deleted (`ExcessChunkFilter`), rather than left behind as stale vectors.
- **Delete** — the document's Qdrant points are removed.
- **Rename / move** (within the same library) — handled as a path change on the same underlying
  item; see [INCREMENTAL_CRAWL_DESIGN.md](INCREMENTAL_CRAWL_DESIGN.md) for the exact mechanics and
  [LAB_VALIDATION.md](LAB_VALIDATION.md) for the validated result.

Full-crawl stale-point pruning (removing points for documents no longer present at all) is **not**
run on incremental cycles — it only runs on a full crawl, since the incremental change log only
tells you what changed, not a complete current inventory to prune against.

## Safety guarantees carried over from full crawl

- The secure-site exclusion guard (`CrawlRootOverlapsSecureSite` at startup, plus a per-document
  runtime check in both the full-crawl and incremental-change code paths) applies identically
  whether incremental crawling is on or off.
- Deterministic, MD5-derived Qdrant point IDs mean a retried cycle re-upserts over the same
  points instead of creating duplicates.

## Known gaps

Not implemented or not validated — see
[INCREMENTAL_CRAWL_DESIGN.md §10.10](INCREMENTAL_CRAWL_DESIGN.md) and
[LAB_VALIDATION.md](LAB_VALIDATION.md) for details:

- Change-tracking pagination beyond a single page.
- Change-token expiry / full reconciliation recovery.
- Moves between separate libraries or site collections (only within-library rename/move was
  validated).
- Concurrent editors modifying the same document during a crawl cycle.
- Libraries larger than the lab's (24 files).
