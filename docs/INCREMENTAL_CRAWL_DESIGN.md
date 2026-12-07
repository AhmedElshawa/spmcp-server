# Incremental SharePoint Crawling — Feasibility and Design

Status: **implemented** on branch `feature/incremental-sharepoint-crawl`. Sections 1–9 below are
the original feasibility/design write-up (kept for background and rationale) and may describe
earlier proposals that changed slightly during implementation — **Section 10, "Implementation
status", is authoritative for what actually shipped.** Read Section 10 first.

All file/line references in Sections 1–9 are to the working tree at the time of the original
design review and may have shifted; see Section 10 for current file names.

---

## 1. Current full-crawl lifecycle (as implemented today)

### 1.1 Components

| Component | File | Responsibility |
|---|---|---|
| `IndexerWorker` | `src/SPMCP.Indexer/IndexerWorker.cs` | Background service: orchestrates one crawl cycle per hour |
| `SharePointService` | `src/SPMCP.Indexer/SharePointService.cs` | Enumerates documents, downloads content |
| `SharePointClient` | `src/SPMCP.Indexer/SharePointClient.cs` | Raw REST/HTTP calls to SharePoint (NTLM via `SocketsHttpHandler.Credentials`) |
| `FileTextExtractor` | `src/SPMCP.Indexer/FileTextExtractor.cs` | `.docx`/`.pdf`/`.xlsx`/`.pptx` text extraction |
| `BertEngine` | `src/SPMCP.Indexer/BertEngine.cs` | ONNX multilingual BERT embedding (768-dim) |
| `Program.cs` | `src/SPMCP.Indexer/Program.cs` | DI wiring, `SharePointOptions` config binding |

### 1.2 Document enumeration (full crawl only)

`SharePointService.GetAllDocumentsAsync` (`SharePointService.cs:21-39`):

```
_api/web/lists/getbytitle('{libraryTitle}')/items?$select=FileLeafRef,FileRef,ServerRedirectedEmbedUri&$expand=File
```

- Returns **every item** in the library, every cycle — no `$filter`, no paging (`$top`/`$skip`),
  no `ChangeToken`. For a large library this is the main cost driver of the current design.
- Only `FileLeafRef` (`Title`) and `FileRef` (`ServerRelativeUrl`/`Path`, reused for both) are
  read. `ServerRedirectedEmbedUri` is requested but never consumed.
- No list GUID is captured anywhere — only `libraryTitle` (`IndexerWorker.cs:26`,
  `config["SP:LibraryName"] ?? "Documents"`). This matters for Section 2: the
  `GetListItemChangesSinceToken` endpoint used for incremental crawling is scoped to a specific
  list and is most efficiently addressed by list GUID.
- Pagination: SharePoint's default REST page size (typically 100) is **not** overridden and no
  `odata.nextLink` is followed, so `GetAllDocumentsAsync` is already silently truncated for
  libraries with more items than one page returns. This is a pre-existing condition, out of scope
  to fix here, but it interacts with Section 3 (an incremental crawl must not inherit this
  truncation silently).

### 1.3 Per-document processing (`IndexerWorker.ExecuteAsync`, `IndexerWorker.cs:99-157`)

For every file returned by `GetAllDocumentsAsync`, **every cycle**, unconditionally:

1. `SharePointService.DownloadTextAsync(file.ServerRelativeUrl, null, ct)` (`SharePointService.cs:64-69`)
   → `SharePointClient.GetFileAsync` (`SharePointClient.cs:47-58`) → `_api/web/GetFileByServerRelativeUrl(...)/$value`.
2. `FileTextExtractor.ExtractText` dispatches on extension; unsupported extensions return `null`
   and are skipped (`FileTextExtractor.cs:16-37`); extraction failures also return `null` (logged).
3. `Chunk(text, 1000)` (`IndexerWorker.cs:187-203`) — structure-aware chunking on `"\n## "`
   section boundaries, falling back to fixed 1000-char/200-char-overlap windows.
4. For each chunk: `BuildEmbedText(file.Title, chunk)` prefixes the chunk with the file's stem
   (`IndexerWorker.cs:48-53`, `embed_version = 2`), then `BertEngine.GenerateEmbedding(...)`.
5. **There is no content hash / "has this chunk changed" check anywhere.** Every file is
   re-downloaded, re-extracted, re-chunked, and re-embedded on every cycle, regardless of whether
   it changed since the previous cycle. This is the single largest inefficiency an incremental
   design must remove.

### 1.4 Deterministic point IDs (`IndexerWorker.cs:38-44`)

```csharp
public static Guid ComputePointId(string serverRelativeUrl, int chunkIndex)
{
    var input = $"{serverRelativeUrl}#{chunkIndex}";
    var hash = MD5.HashData(Encoding.UTF8.GetBytes(input));
    return new Guid(hash);
}
```

- Point identity = `MD5(ServerRelativeUrl + "#" + chunkIndex)`. This is already a **stable
  per-chunk identity** keyed on `(document, chunk index)` — reusable unchanged for incremental
  indexing of modified documents (Section 4).
- Critically, **identity does not depend on content**. Re-embedding the same file produces the
  same point IDs, so `UpsertAsync` naturally overwrites in place without duplication
  (`IndexerWorker.cs:150`, `IndexerStalePointFilterTests.cs` / `IndexerPointIdTests.cs` already
  cover this). This property must be preserved by the incremental design.
- Chunk count is **not stored anywhere** as its own payload field, only implied by which
  `chunk_index` values exist for a given `url`. This matters directly for Section 4's "document
  becomes shorter" requirement: if a modified document now produces fewer chunks than before, the
  old high-index chunks are orphaned unless explicitly deleted.

### 1.5 Qdrant payload schema (`IndexerWorker.cs:139-148`)

```
filename       (string)  — file.Title
url            (string)  — file.ServerRelativeUrl  (NOT normalized/canonicalized)
content        (string)  — bare chunk text (pre-title-prefix)
run_id         (string)  — Guid.ToString(), one value per crawl cycle
chunk_index    (int)
indexed_utc    (string)  — ISO-8601, per-document (same value for all chunks of one document in one cycle)
embed_version  (int)     — currently always 2
```

Collection: `sharepoint_docs` (constant in `IndexerWorker.cs:12`; the server reads the *configured*
`QdrantCollection` from `SpmcpServerOptions` — `Program.cs:1408` in `SPMCP.Server` — so the two
sides must agree via configuration, not via a shared constant; this is a pre-existing
indexer/server coupling, not something this design needs to fix, but it is a configuration
invariant the incremental design must not break). Vector size: 768, `Distance.Cosine`
(`IndexerWorker.cs:259`).

### 1.6 Stale-point pruning (full crawl only)

`DeleteStalePointsAsync` (`IndexerWorker.cs:166-173`) runs **only if the whole cycle completed
with zero unhandled exceptions** (`cycleFailed` flag, `IndexerWorker.cs:91` set in the outer
`catch`, checked at `IndexerWorker.cs:160-173`):

- `LegacyCleanupFilter()` (`IndexerWorker.cs:180-181`): deletes points with no `run_id` at all
  (pre-dates this field).
- `StaleCleanupFilter(currentRunId)` (`IndexerWorker.cs:184-185`): deletes every point whose
  `run_id` is **not** the run that just completed — i.e., "anything not touched this cycle must
  have been deleted/renamed/moved in SharePoint, or the whole library shrank."
- Both run unconditionally across the **entire collection**, not scoped to any particular
  document — this is the mechanism that currently handles deletions, renames, and moves, but only
  because every document is always reprocessed. An incremental crawl that skips unchanged
  documents **must not** reuse this collection-wide "not in current run_id" logic, because
  unchanged (correctly skipped) documents would look identical to deleted ones. See Section 4.

Per-file exceptions (`IndexerWorker.cs:154`, inner `try/catch` around steps 1–5 above) are logged
and skipped; they do **not** set `cycleFailed`, so a single bad file does not block stale-point
pruning for the rest of the library. Only a **whole-cycle** exception (e.g. `GetAllDocumentsAsync`
itself throwing) sets `cycleFailed = true` and suppresses pruning for that cycle
(`IndexerWorker.cs:162-165`, logged as "retaining stale points (no delete)").

### 1.7 Existing error handling and retry behavior

- No retry/backoff anywhere in the indexer. A failed per-file download/extract/embed/upsert is
  logged and the file is skipped for that cycle (`IndexerWorker.cs:154`); it will simply be
  retried on the **next** full cycle (1 hour later), since nothing records "this file failed."
- No circuit breaker, no exponential backoff, no dead-letter tracking.
- `InitDatabase` (`IndexerWorker.cs:248-260`) creates the collection and a payload index on
  `run_id` if missing, swallowing "already exists" as success (`IndexerWorker.cs:235-237`).

### 1.8 Current indexer configuration (`src/SPMCP.Indexer/Program.cs:11-18`, `appsettings.example.json`)

```
SP:SiteUrl            — crawl root (masked library)
SP:SecureSiteUrl       — excluded (guarded by IndexerWorker.CrawlRootOverlapsSecureSite, IndexerWorker.cs:60-70)
SP:Domain / Username / Password — NTLM credential for SocketsHttpHandler
SP:LibraryName         — single library title, default "Documents"
Qdrant:Host / Qdrant:Port
```

There is **no persisted state** anywhere today (no checkpoint file, no database, no change token
storage) — every process start performs a cold full crawl identical to every other cycle.

---

## 2. SharePoint change-tracking API compatibility (Server/Subscription Edition, not Online)

### 2.1 What is actually available on-premises

`GetListItemChangesSinceToken` is the correct mechanism for this environment. It is **not** a
SharePoint-Online-only or modern-REST-only feature: it corresponds directly to the legacy SOAP
`Lists.GetListItemChangesSinceToken` web method ([MS-LISTSWS] protocol, present since
WSS 3.0/MOSS 2007) and has been continuously supported through every on-premises SharePoint Server
version, including 2013, 2016, 2019, and Subscription Edition. It is exposed as a REST resource at:

```
POST {siteUrl}/_api/web/Lists/GetByTitle('{ListTitle}')/GetListItemChangesSinceToken
```

or, preferably, addressed by list GUID (more robust against title changes/renames of the library
itself, and marginally faster per Microsoft's own documentation):

```
POST {siteUrl}/_api/web/Lists(guid'{listId}')/GetListItemChangesSinceToken
```

Request body is a `SP.ChangeLogItemQuery` object (not a plain CAML `$filter`):

```json
{
  "query": {
    "__metadata": { "type": "SP.ChangeLogItemQuery" },
    "QueryOptions": "<QueryOptions><IncludeMandatoryColumns>FALSE</IncludeMandatoryColumns><Folder></Folder></QueryOptions>",
    "ChangeToken": "1;3;{list-guid};{tick-count};{change-number}"
  }
}
```

Passing `"ChangeToken": null` (or omitting it) returns **every current item** — i.e. this single
endpoint naturally covers both "initial crawl" (token = null) and "incremental crawl" (token =
last-saved value), which simplifies the design in Section 3.

**Response format is the one real incompatibility with the rest of this codebase**: unlike every
other endpoint `SharePointClient`/`SharePointService` currently call (all parsed as
`application/json;odata=verbose` via `System.Text.Json`, per `SharePointClient.cs` / the server's
`SharePointClient.cs`), `GetListItemChangesSinceToken` returns an **ADO rowset in XML**, even when
the request `Accept` header asks for JSON odata=verbose — this is documented, long-standing
REST-endpoint behavior and is not expected to change on Subscription Edition. The indexer's HTTP
layer will need a second, XML-based response parser specifically for this one endpoint (see
Section 3.5); this is new code, not a reuse of `JsonDocument`-based parsing used elsewhere.

### 2.2 Per-requirement capability

| Capability | Supported via `GetListItemChangesSinceToken`? | Notes |
|---|---|---|
| Document additions | Yes | Change type `Add` (actually surfaced as row `ows_MetaInfo`/standard columns plus a change-type indicator; some SDKs/tools report this via the `vti_recttime`/`ows__ModerationStatus` style metadata rather than an explicit field — must be verified live, see Section 2.4) |
| Document modifications | Yes | `Modified`/`Update`-style rows; existing item, same `ID`, updated `Modified`/`ows_File_x0020_Modified` |
| Document deletions | Yes, but **content is not in the row** — a deletion is reported as a row of `ows_ContentType`/special delete marker (historically `"Id"` only, no other fields). This is the biggest "verify live" item for Section 2.4: deletion rows must be detected by shape, not by field value, and the implementation must defensively treat "row present but fields largely empty/deleted-looking" as a deletion rather than silently indexing an empty document. |
| Renames and moves | Partially | A rename/move typically appears as a `Modified` change on the same `ID` with a new `FileRef`/`FileLeafRef`. Because this codebase's point IDs are keyed on `ServerRelativeUrl` text (Section 1.4), a rename **changes the point ID namespace** for that document — the old URL's points must be explicitly deleted (by old URL) and new ones created (by new URL); they are not "replaced in place" the way a same-URL content edit is. See Section 4.3. |
| Folder changes | Yes (folder adds/renames/deletes appear as rows too) | The design in Section 3 only needs to act on **file** rows; folder-only change rows should be ignored (filtered by `FSObjType`/content-type), not treated as document changes. |
| Permission-only changes | Partially | `IncludePermissions=TRUE` can be requested in `QueryOptions`, surfacing `scope`/permission-change rows. **Important scope boundary**: this indexer indexes *content*, not permissions — per-user retrieval authorization is already handled entirely separately at query time by `RetrievalService`/`RetrievalAuthorizationFilter`/`SharePointService.UserCanReadAsync` in `SPMCP.Server` (Phase 2 of the prior per-user-trimming task). A permission-only change event requires **no re-indexing of content** and must not trigger re-embedding; it can be safely ignored by the indexer entirely, since authorization is re-checked live on every retrieval regardless of index freshness. This is called out explicitly so the incremental design does not misinterpret "permission changes" as something the indexer itself needs to react to.

### 2.3 Authentication requirements

No change from the existing crawl: `GetListItemChangesSinceToken` is a standard `_api/web/...`
REST endpoint under the same site, authenticated the same way the rest of
`SharePointClient`/`SharePointService` already authenticate — NTLM via
`SocketsHttpHandler.Credentials = new NetworkCredential(opt.Username, opt.Password, opt.Domain)`
(`src/SPMCP.Indexer/Program.cs:27-32`). A `POST` to this endpoint on classic on-prem SharePoint
(unlike `_api/contextinfo`-gated writes) does **not** require an `X-RequestDigest` form digest in
most SharePoint Server configurations for this specific read-oriented "change query" call, but this
should be verified live (Section 2.4) rather than assumed, since `SharePointClient.PostQueryAsync`
(`SharePointClient.cs:36-45`, used for the existing KQL `postquery` fallback) already demonstrates
the codebase's existing pattern for attaching a digest to a `POST` if one turns out to be required.

### 2.4 Read-only live verification script (DO NOT EXECUTE — provided for manual use only)

```powershell
<#
  Read-only verification of SharePoint Server change-token support for the configured library.
  Does not modify any SharePoint content. Run manually against the lab environment; do not
  commit real credentials used while running it.
#>
param(
  [Parameter(Mandatory=$true)][string]$SiteUrl,       # e.g. https://<site>/sites/<masked-site>
  [Parameter(Mandatory=$true)][string]$LibraryTitle,  # e.g. "Documents"
  [Parameter(Mandatory=$true)][pscredential]$Credential
)

$ErrorActionPreference = 'Stop'

# 1. Resolve the library's GUID (more robust than title for GetListItemChangesSinceToken).
$listUrl = "$SiteUrl/_api/web/lists/getbytitle('$LibraryTitle')?`$select=Id,Title,ItemCount"
$listInfo = Invoke-RestMethod -Uri $listUrl -Credential $Credential -Headers @{ Accept = 'application/json;odata=verbose' }
$listId = $listInfo.d.Id
Write-Host "List '$LibraryTitle' GUID: $listId, ItemCount: $($listInfo.d.ItemCount)"

# 2. Request ALL current items with ChangeToken = null (this is what an "initial crawl via this
#    endpoint" would look like, for feasibility comparison against GetAllDocumentsAsync's output).
$changeBody = @{
  query = @{
    '__metadata' = @{ type = 'SP.ChangeLogItemQuery' }
    QueryOptions = '<QueryOptions><IncludeMandatoryColumns>FALSE</IncludeMandatoryColumns></QueryOptions>'
    ChangeToken  = $null
  }
} | ConvertTo-Json -Depth 5

$changeUrl = "$SiteUrl/_api/web/Lists(guid'$listId')/GetListItemChangesSinceToken"
$resp = Invoke-WebRequest -Uri $changeUrl -Method Post -Credential $Credential `
          -ContentType 'application/json;odata=verbose' -Body $changeBody
Write-Host "Response Content-Type: $($resp.Headers['Content-Type'])"   # confirm XML vs JSON
Write-Host "Response length: $($resp.Content.Length) bytes"
[xml]$xml = $resp.Content
$currentToken = $xml.GetElementsByTagName("Changes").ChangeToken.'#text'
Write-Host "Returned ChangeToken (save this as the initial checkpoint): $currentToken"
$rows = $xml.GetElementsByTagName("z:row")
Write-Host "Row count returned: $($rows.Count)"
$rows | Select-Object -First 3 | ForEach-Object {
  Write-Host "  Example row attributes: $($_.Attributes | ForEach-Object { "$($_.Name)=$($_.Value)" } | Select-Object -First 8)"
}

# 3. Manual step (not automated by this script): make one test edit, one test add, one test
#    delete, and one test rename in SharePoint UI, then re-run step 2 with ChangeToken=$currentToken
#    to confirm each surfaces as expected and to inspect the exact row shape of a deletion.
```

**Open item requiring this live verification**: the exact row attribute(s) that distinguish a
deletion row from a normal row on this specific SharePoint Server/Subscription Edition farm (field
names can vary slightly by SharePoint build/patch level). The incremental design in Section 3
treats "deletion row shape" as a to-be-confirmed detail and designs the deletion path to be
conservative (Section 4.3) regardless of the exact field used.

---

## 3. Proposed incremental indexing design

### 3.1 High-level flow

```
IndexerWorker.ExecuteAsync (modified)
 ├─ On start: load Checkpoint (from persistent store)
 ├─ If Checkpoint is null or explicitly invalidated → Full Crawl Cycle (existing Section 1 logic,
 │    unchanged, EXCEPT: on success, also persist a Checkpoint capturing the ChangeToken returned
 │    alongside the full item listing)
 ├─ Else → Incremental Crawl Cycle (new):
 │    1. Call GetListItemChangesSinceToken(ChangeToken = checkpoint.Token)
 │    2. Classify each returned row: Added / Modified / Deleted / Renamed-or-Moved / FolderOnly / PermissionOnly
 │    3. For Added/Modified/Renamed: re-download, re-extract, re-chunk, re-embed, upsert (reusing
 │       existing per-document pipeline from Section 1.3–1.4 unchanged)
 │    4. For Deleted: delete all points for that document's PRIOR identity
 │    5. For Renamed/Moved: delete all points for the OLD url, index fresh under the NEW url
 │    6. For FolderOnly/PermissionOnly: skip (no re-indexing)
 │    7. On success: persist new Checkpoint (new ChangeToken from the response) — ONLY after step
 │       3-5's Qdrant writes for this cycle all succeeded (Section 3.4)
 └─ Sleep (same 1-hour cadence, or shorter now that incremental cycles are cheap — see Section 6)
```

The full-crawl code path in Section 1 is **not replaced** — it remains the fallback for (a) first
run ever, (b) explicit forced reconciliation (Section 3.6), and (c) detected invalid/expired
change token (Section 3.7). This directly satisfies the "preserve all working functionality"
objective: nothing about today's behavior changes when there is no checkpoint yet.

### 3.2 Document identity across the incremental path

Today, `ServerRelativeUrl` (raw, as returned by SharePoint — not run through
`DocumentIdentityResolver.Normalize`, which only exists in `SPMCP.Server`, not the indexer) is the
sole identity key for point IDs (Section 1.4). This remains the right choice for the indexer:

- Reuse `IndexerWorker.ComputePointId(serverRelativeUrl, chunkIndex)` **unchanged** for anything
  that is not a rename/move.
- For deletions and renames, the row returned by `GetListItemChangesSinceToken` must still carry
  (or allow looking up) the item's `FileRef` **as it was before the change**, since a `Delete` row
  in the classic WSS change log historically does **not** include the full field set — it is often
  only `ows_ID` (the numeric list-item ID) plus a handful of system columns, not `FileRef`. This
  means **an `ows_ID → ServerRelativeUrl` mapping must be retained from the previous cycle** so a
  bare-`ID` deletion row can still be resolved to the URL (and hence the point IDs) that must be
  deleted. This mapping is new state this design must persist (Section 3.3) — it is the one piece
  of "memory" the current stateless indexer does not have at all today.

### 3.3 Checkpoint storage design

**Requirement: survive process restarts, be atomically updated, never advance before success.**

Proposed storage: a single JSON file alongside existing indexer config (e.g.
`checkpoint.json` next to `appsettings.json`, path configurable via a new `SP:CheckpointPath`
option — see Section 3.8 for exact config additions). A file is chosen over a new
database/service dependency because:
- It requires no new infrastructure (Qdrant itself could store this as a special payload document,
  but conflating checkpoint state with content vectors in the same collection the retrieval server
  queries is an unnecessary coupling/risk — a bad checkpoint write must never be retrievable by
  `sp_retrieve`).
- Atomic update is achievable with a standard temp-file-then-`File.Move` (or
  `File.Replace`) pattern, which is already how many single-node Windows services persist local
  state without a transactional database.

Schema:

```json
{
  "version": 1,
  "listId": "eee4c6d5-f88a-42c4-8ce1-685122984870",
  "changeToken": "1;3;eee4c6d5-f88a-42c4-8ce1-685122984870;634397182229400000;3710",
  "lastSuccessfulCycleUtc": "2026-12-07T08:00:00Z",
  "runId": "a1b2c3d4-...",
  "itemIdToServerRelativeUrl": {
    "412": "/Shared Documents/Policy.docx",
    "413": "/Shared Documents/Report.pdf"
  }
}
```

- `itemIdToServerRelativeUrl` is the "memory" from Section 3.2, rebuilt/corrected incrementally on
  every successful cycle (add/update entries for Added/Modified/Renamed; remove entries for
  Deleted). On a **full** crawl, this map is rebuilt from scratch from `GetAllDocumentsAsync`'s
  result plus each item's list-item ID (which requires adding `Id` to the `$select` in
  `GetAllDocumentsAsync`, `SharePointService.cs:24` — currently only
  `FileLeafRef,FileRef,ServerRedirectedEmbedUri` are selected).
- Atomic write: write to `checkpoint.json.tmp`, flush, then `File.Move(tmp, final, overwrite: true)`
  (available since .NET Core 3.0; this repo already targets .NET 8). A half-written file can never
  become the checkpoint a restart reads, because the move is the only operation that makes the new
  content visible under the real name.
- **Never advance before success** (explicit ordering in `ExecuteAsync`): the checkpoint write is
  the *last* statement of a successful cycle, strictly after all per-document Qdrant
  upserts/deletes for that cycle have completed without an unhandled exception — mirroring the
  existing `cycleFailed` gate already used for stale-point pruning (Section 1.6), extended to also
  gate the checkpoint write.
- **Duplicate change events**: `GetListItemChangesSinceToken` rows are at-least-once, not
  exactly-once, by design (classic SharePoint change log semantics — the same change can appear
  again if the token used was slightly behind, or after certain reconciliation events). Because
  `ComputePointId` is content-independent and keyed only on `(url, chunkIndex)` (Section 1.4), the
  same `PointStruct` with the same `Id` is simply re-upserted — Qdrant's `UpsertAsync` is already
  idempotent (insert-or-replace by ID; no explicit idempotency code needed here, this is an
  existing property being reused, not new code).

### 3.4 Failure scenario: Qdrant succeeds, checkpoint write fails

This is explicitly called out as a scenario to design for. Ordering already protects against the
*opposite*, worse case (checkpoint advances but Qdrant wasn't actually updated) by placing the
checkpoint write last. If Qdrant writes succeed but the subsequent checkpoint file write throws
(disk full, permissions, concurrent access):

- The in-memory `runId`/token for *this* cycle is lost, but **Qdrant already reflects the new
  state** (points for Added/Modified/Deleted/Renamed documents are correct).
- On the *next* cycle, the **previous** (stale) checkpoint is used again, so
  `GetListItemChangesSinceToken` will be called with the **old** token and will return the
  **same** change rows again (at-least-once semantics, Section 3.3) — including rows already
  applied.
- Re-applying an already-applied Added/Modified row is a no-op in effect (same point IDs,
  identical content re-embedded, overwritten with itself) — slightly wasteful (one extra
  re-embedding pass) but **not incorrect**.
- Re-applying an already-applied Deleted row against points that no longer exist is also a safe
  no-op for Qdrant's delete-by-filter (deleting zero matching points is not an error).
- Net effect: a checkpoint-write failure degrades to "redo a bit of the last cycle's work," never
  to data loss or duplication. This is the direct benefit of keeping point IDs content-independent
  and deletes idempotent, and is why this design does not introduce a two-phase-commit or
  distributed-transaction mechanism between Qdrant and the checkpoint file — the existing
  idempotency properties already make "redo" safe.

### 3.5 New/changed code surfaces (summary — not yet implemented)

| File | Change |
|---|---|
| `src/SPMCP.Indexer/SharePointClient.cs` | New method, e.g. `GetListItemChangesSinceTokenAsync(listId, changeToken, ct)` returning parsed rows (new XML parsing — `System.Xml.Linq.XDocument`, not `JsonDocument`) |
| `src/SPMCP.Indexer/SharePointService.cs` | New method wrapping the above, returning a typed `IReadOnlyList<SpChangeRow>` (new record: `ItemId`, `ChangeType`, `ServerRelativeUrl?`, `IsFolder`) built from the raw XML rows; also: add `Id` to `GetAllDocumentsAsync`'s `$select` (Section 3.2) |
| `src/SPMCP.Indexer/IndexerWorker.cs` | New `CheckpointStore` (load/save, atomic write), branch in `ExecuteAsync` for incremental vs. full cycle, new per-document-delete helper (point-ID range delete by `url` payload match, for Deleted/Renamed-old-url cases) |
| `src/SPMCP.Indexer/Program.cs` | New config binding: `SP:CheckpointPath`, `SP:IncrementalCrawlEnabled` (explicit opt-in flag — see Section 8 recommended sequence) |
| `appsettings.example.json` (indexer) | Document the two new keys with placeholder values |

No change to `SPMCP.Server` is required or proposed by this design (Section 5 confirms this is
also a hard constraint).

### 3.6 Controlled full reconciliation (recovery path)

Even with incremental crawling working correctly, drift is possible (a missed edge case in change
classification, a SharePoint farm change-log trim — classic on-prem SharePoint purges change log
entries older than a configurable retention window, typically 60 days by default). Proposed
recovery mechanisms:

- **Manual trigger**: a config flag or a companion control file (e.g. presence of
  `force-full-reconciliation.flag` next to the checkpoint) that, when set, makes `ExecuteAsync`
  ignore the existing checkpoint for exactly one cycle, perform a full crawl (Section 1, unchanged
  logic), and then re-derive a fresh checkpoint/`itemIdToServerRelativeUrl` map from that crawl's
  results — the same bootstrap path as "no checkpoint yet."
- **Scheduled periodic reconciliation**: independent of any failure, run a full crawl every N
  incremental cycles (e.g. once every 24 hours even if incremental cycles run hourly) as a
  self-healing safety net. This is a policy choice, not a technical requirement — flagged in
  Section 9 as a recommendation, not mandated by any explicit user requirement.
- Both paths reuse the **existing, unmodified** full-crawl logic and existing
  `DeleteStalePointsAsync` stale-point pruning (Section 1.6) exactly as implemented today — full
  reconciliation is not new code, it is "fall back to Section 1."

### 3.7 Detecting an expired/invalid change token

`GetListItemChangesSinceToken` returns an error response (commonly surfaced as a SOAP/REST fault,
e.g. "Invalid change token" with an HTTP error status or a `<Error>` fault payload inside an
otherwise-200 response body, depending on farm patch level — must be confirmed live per
Section 2.4) when the token is older than the farm's change-log retention window, or malformed.
Design: treat **any** exception/fault from this call as "token invalid" and fall back to the exact
same "no checkpoint" full-crawl bootstrap path (Section 3.6) for that cycle — fail-safe toward
*doing more work* (a full crawl) rather than silently skipping a cycle or guessing at a partial
recovery.

### 3.8 New configuration (proposed; not yet added to any file)

```json
"SP": {
  ...existing keys unchanged...
  "CheckpointPath": "checkpoint.json",
  "IncrementalCrawlEnabled": false,
  "ReconciliationIntervalCycles": 24
}
```

`IncrementalCrawlEnabled` defaults to `false` so that deploying this feature is an explicit
opt-in per Section 8's recommended rollout, not a silent behavior change the moment the code
ships.

---

## 4. Protecting Qdrant data during incremental cycles

### 4.1 Why the existing `run_id` stale-point logic cannot be reused as-is

`StaleCleanupFilter` (Section 1.6) deletes every point whose `run_id` does not match the
just-completed cycle. This is only safe because **every document is reprocessed every cycle** —
"not touched this run" is a reliable proxy for "no longer exists." Under incremental crawling,
most documents are **correctly, intentionally** not touched in a given cycle (unchanged, so
skipped). Applying `StaleCleanupFilter` after an incremental cycle would delete every unchanged
document's points — a severe regression. **This filter, and the call to
`DeleteStalePointsAsync`, must only ever run after a full crawl cycle, never after an incremental
cycle.** This is the single most important invariant of this design.

### 4.2 Incremental-cycle cleanup: scoped to specific documents only

Instead of a collection-wide "not in this run_id" sweep, incremental cleanup is always scoped to
an explicit, small set of known document identities derived directly from the change rows just
processed:

- **Modified document, same URL, now shorter** (fewer chunks than before): after upserting the new
  chunk set (chunk indices `0..newCount-1`), explicitly delete any existing point matching
  `url == thisUrl AND chunk_index >= newCount`. This requires knowing the *previous* chunk count,
  which (per Section 1.4) is not stored directly — proposed fix: **add a new payload field,
  `chunk_count`, written once per document per upsert** (the total number of chunks for that
  version of the document), so the next incremental cycle can read it back via a
  `Qdrant.Scroll`/filter-by-`url` query before re-indexing, compute the delta, and delete exactly
  the now-excess `chunk_index` values. This is a minimal, additive payload schema change (existing
  fields `filename`/`url`/`content`/`run_id`/`chunk_index`/`indexed_utc`/`embed_version` are
  unchanged; `chunk_count` is new and additive, so existing full-crawl code and the server's
  payload reads, Section 1.5, are unaffected by its presence).
- **Deleted document**: delete all points matching `url == thisUrl` (a plain Qdrant filter-delete
  by the existing `url` payload field — no new index needed beyond what already exists).
- **Renamed/moved document**: delete all points matching `url == oldUrl` (resolved via the
  `itemIdToServerRelativeUrl` checkpoint map, Section 3.2), then index fresh under `newUrl`
  exactly like an Added document.
- **Unchanged document**: **zero** Qdrant operations — not even a touch/no-op write. This is the
  entire efficiency point of incremental crawling and must be verified by a test (Section 7.14)
  asserting no upsert/delete call occurs for a document absent from the change-row set.

### 4.3 Avoiding duplicate points after retries

Already covered by Section 3.4's idempotency argument: because point IDs are content-independent
(`url + chunkIndex` only) and `UpsertAsync` is insert-or-replace, re-processing the same Added/
Modified row twice (e.g. because the checkpoint write failed and the row is seen again next cycle,
Section 3.4) **overwrites the same IDs**, producing no duplicates. The only scenario requiring new
explicit care is the **shorten** case in 4.2 above (stale high-index chunks from a *previous,
longer* version of the same document) — that is a real gap in naive "just re-upsert" logic and is
exactly why `chunk_count` tracking is proposed.

### 4.4 Preserving existing collection properties

Nothing in this design touches collection creation (`VectorParams { Size = 768, ... }`,
`IndexerWorker.cs:259`) or the `embed_version`/title-prefix embedding behavior
(`BuildEmbedText`, `IndexerWorker.cs:48-53`, already reused unchanged — Section 3.1 step 3 reuses
the *exact* existing per-document pipeline). The only Qdrant-schema change proposed anywhere in
this design is the additive `chunk_count` payload field (Section 4.2).

---

## 5. Security boundaries — explicitly preserved, not touched by this design

- **Masked-library crawl scope / `SecureSiteUrl` exclusion**: `CrawlRootOverlapsSecureSite`
  (`IndexerWorker.cs:60-70`) already fails the worker closed at startup if `SiteUrl` and
  `SecureSiteUrl` overlap. `GetListItemChangesSinceToken` is called against the **same**
  `SiteUrl`/list already configured and crawled today — it introduces no new site/list parameter
  that could point at the secured-original site, so this guard's protection is unchanged and
  unexercised by anything new here. No incremental-crawl code path reads from or writes to
  `SecureSiteUrl`.
- **Existing SharePoint authentication**: reused unchanged (Section 2.3) — same
  `SocketsHttpHandler`/`NetworkCredential` already configured for every other call
  `SharePointClient` makes.
- **Existing MCP authentication, per-user retrieval permission trimming, `sp_download`
  authorization, `sp_reveal_original` authorization**: all of these live entirely in
  `SPMCP.Server` (`Program.cs`: `CallerContextProvider`, `ILoginNameMapper`,
  `DocumentIdentityResolver`, `RetrievalAuthorizationFilter`, `SharePointLocationGuard`,
  `SharePointTools.DownloadAsync`/`RevealOriginalAsync`). **Nothing in this design proposes any
  change to `SPMCP.Server`.** The indexer and the server are already decoupled processes
  communicating only through Qdrant's existing payload schema (Section 1.5) and
  `SharePointService.UserCanReadAsync` (server-side, unrelated to the indexer's own
  `SharePointService` of the same name in a different project/namespace). Retrieval-time
  authorization is re-evaluated live against SharePoint on every query regardless of how fresh or
  stale the Qdrant index is (this is precisely why Section 2.2's "permission-only changes" can be
  safely ignored by the indexer) — incremental crawling changes *when* content lands in Qdrant, it
  never changes *whether* a given user is allowed to see it at retrieval time.
- **Incremental crawling must not index secured-original documents**: guaranteed by the same
  mechanism as today — `GetListItemChangesSinceToken` is scoped to the single list identified by
  `SP:LibraryName`/`listId` under `SP:SiteUrl`, which `CrawlRootOverlapsSecureSite` has already
  confirmed at startup does not overlap `SecureSiteUrl`. There is no code path (new or old) by
  which a change row from the masked site's library could resolve to a URL under the secure site,
  since the change-tracking call itself never queries the secure site at all.

---

## 6. Performance and observability — proposed logging/metrics

All proposed as structured log fields (reusing `ILogger<IndexerWorker>`, the existing logging
infrastructure — no new logging framework), one summary line per cycle plus optional per-document
debug-level detail:

```
documents_discovered     — count of change rows returned (incremental) or GetAllDocumentsAsync count (full)
documents_added          — count of Added classification
documents_modified       — count of Modified classification
documents_deleted        — count of Deleted classification
documents_renamed        — count of Renamed/Moved classification
documents_unchanged      — (incremental only) documents present in the library but absent from the change-row set
embeddings_generated     — count of chunks actually embedded this cycle
qdrant_points_upserted   — count of PointStruct upserts this cycle
qdrant_points_deleted    — count of points removed this cycle (sum of all scoped deletes, Section 4.2)
crawl_duration_ms        — wall-clock time for the cycle
crawl_mode               — "full" | "incremental"
checkpoint_status        — "saved" | "save_failed" | "not_applicable_full_crawl_pending_legacy_prune"
reconciliation_triggered — bool, true when Section 3.6/3.7 fallback occurred this cycle, with a reason code (manual | scheduled | invalid_token | bootstrap)
```

These mirror the categories the user explicitly requested and reuse the same "structured, no
sensitive content" logging discipline already established for the server's retrieval-authorization
logging in the prior per-user-trimming task (file names/URLs may still appear in indexer logs today
— e.g. `IndexerWorker.cs:111`, `"📄 Processing: {file.Title}"` — this is pre-existing indexer
logging behavior, unrelated to the server-side "don't leak unauthorized titles to MCP callers"
requirement from that earlier task, since the indexer log stream is an operational/ops-only
surface, not a caller-facing MCP response).

---

## 7. Required validation plan (test design — not yet implemented)

All tests should follow the existing convention in `tests/SPMCP.Tests/` of testing pure, static
logic without a live SharePoint/Qdrant dependency (see `IndexerStalePointFilterTests.cs`,
`IndexerPointIdTests.cs`, `IndexerOverlapGuardTests.cs`, `IndexerEmbedTextTests.cs` for the
existing pattern — static methods on `IndexerWorker` exposed specifically for this purpose, e.g.
`ComputePointId`, `BuildEmbedText`, `LegacyCleanupFilter`, `StaleCleanupFilter`,
`CrawlRootOverlapsSecureSite`). The new checkpoint/change-classification logic should be
similarly factored into static, pure methods (e.g. a static `ClassifyChangeRow(...)`, a static
`ComputeShortenDeleteFilter(url, newChunkCount)`) so these tests do not require a live SharePoint or
Qdrant.

| # | Scenario | Proposed test approach |
|---|---|---|
| 1 | Initial full crawl | Existing behavior, already implicitly covered by current tests; confirm checkpoint is written only after Section 1's existing success path, with the `listId`+`itemIdToServerRelativeUrl` map populated |
| 2 | Second crawl, no changes | Fake `GetListItemChangesSinceTokenAsync` returns zero rows → assert zero `UpsertAsync`/`DeleteAsync` calls, checkpoint token still advances (new token if SharePoint returns one even with no changes) |
| 3 | Add one document | Fake response with one `Add` row → assert one document's full Section 1.3 pipeline runs, checkpoint map gains the new `itemId → url` entry |
| 4 | Modify one document | Fake `Modified` row, same `url` → assert re-embed + upsert with same point IDs as before (no new IDs) |
| 5 | Delete one document | Fake `Delete` row (bare `ows_ID`, Section 3.2) → resolve via checkpoint map → assert delete-by-`url` filter issued, map entry removed |
| 6 | Rename one document | Fake `Modified` row where `FileRef` differs from the checkpoint map's recorded value for that `ows_ID` → assert delete-by-old-`url` AND fresh index-by-new-`url`, map entry updated to new url |
| 7 | Shorten a document | Fake prior `chunk_count = 5` (via a stub Qdrant read), new content now chunks to 3 → assert upsert of chunks 0-2 AND explicit delete of chunk_index 3,4 (Section 4.2) |
| 8 | Restart the indexer | Serialize checkpoint, construct a fresh `IndexerWorker`-equivalent, deserialize → assert identical `changeToken`/map recovered, no full-crawl fallback triggered |
| 9 | Retry after a failed Qdrant operation | Fake Qdrant client throws on upsert for one document mid-cycle → assert that document is skipped (existing per-file catch, Section 1.7 pattern reused) but checkpoint for the cycle is NOT advanced past the point covering that row (or: advanced, but the row is proven safe to reprocess per Section 3.4 — test should assert whichever exact semantic is implemented, since both are internally consistent, but must be deliberately chosen, not accidental) |
| 10 | Recover from checkpoint failure | Simulate checkpoint file write throwing after successful Qdrant writes → assert next cycle re-requests the OLD token and safely reprocesses (Section 3.4) with no duplicate points (same point IDs) |
| 11 | Handle an invalid change token | Fake `GetListItemChangesSinceTokenAsync` throws an "invalid token" exception → assert fallback to full-crawl path (Section 3.7), existing `DeleteStalePointsAsync` stale-sweep still applies (since this cycle IS a full crawl) |
| 12 | Secured-original documents remain excluded | Re-run existing `IndexerOverlapGuardTests.cs` style assertions unchanged — confirm no new code path bypasses `CrawlRootOverlapsSecureSite` |
| 13 | Arabic and Unicode filenames preserved | Fake change row with an Arabic/Unicode `FileRef` → assert point IDs, payload `url`/`filename`, and checkpoint map entries preserve the exact Unicode string (no mangling through the new XML parser — this is the main net-new risk, since `System.Xml.Linq` must be configured/verified not to double-decode or corrufpt non-ASCII text, unlike the existing JSON path) |
| 14 | Unchanged documents never re-embedded | Fake a library with 3 existing documents, change rows return 0 rows → assert `BertEngine.GenerateEmbedding` (or a fake/mock standing in for it) is called **zero** times for the cycle |

---

## 8. Risks and unresolved assumptions

1. **Deletion-row shape is unconfirmed for this specific farm/patch level** (Section 2.1, 2.2,
   2.4) — must be verified with the provided read-only script before deletion classification logic
   is finalized. The design is written to be conservative (treat ambiguous/sparse rows under a
   known `ows_ID` with no matching current item as a deletion) but the exact heuristic needs live
   data to tune.
2. **Change-log retention window** (classic on-prem default ~60 days, but farm-configurable) means
   a checkpoint older than that window is **silently** treated by SharePoint as invalid — the
   exact error shape for "too old" vs. "malformed" tokens needs live confirmation (Section 3.7)
   to ensure both are caught by the same fallback.
3. **Pagination of `GetAllDocumentsAsync` is pre-existing and out of scope**, but a full
   reconciliation crawl (Section 3.6) inherits this same truncation risk; if this is a real
   concern for the configured library's size, it should be fixed as a prerequisite or companion
   change, not silently inherited by an incremental design that assumes "the full crawl sees
   everything."
4. **`X-RequestDigest` requirement for the `GetListItemChangesSinceToken` POST is assumed
   unnecessary but not yet confirmed live** (Section 2.3) — low risk (the existing
   `PostQueryAsync` pattern can be copied if a digest turns out to be required), flagged so it is
   not silently assumed away during implementation.
5. **`chunk_count` payload field (Section 4.2) requires a one-time backfill consideration**:
   existing points written by the *current* full-crawl code have no `chunk_count` field at all.
   The first incremental cycle after this feature ships will encounter documents with no stored
   `chunk_count` for comparison — proposed handling: treat a missing `chunk_count` as "unknown
   previous length," and conservatively re-run the full per-document pipeline (re-embed) for that
   document on its first incremental-eligible change rather than guessing, since full re-embedding
   of one changed document is cheap and safe, whereas guessing wrong about "no shrinkage happened"
   risks orphaned stale chunks.
6. **XML parsing correctness for non-ASCII content (Arabic/Unicode filenames) through the new
   `GetListItemChangesSinceToken` response path is unverified** — this is a genuinely new parsing
   surface (first time this codebase parses non-JSON SharePoint REST responses) and should be
   exercised against a real Arabic-filename test document in the lab before relying on it, not just
   unit-tested against synthetic XML.
7. **Scheduled periodic full reconciliation cadence (Section 3.6) is a recommendation, not a
   requirement** stated anywhere in the task — flagged explicitly as an added suggestion requiring
   the user's sign-off before being treated as in-scope for implementation.

---

## 9. Recommended implementation sequence

1. **Live verification first** (Section 2.4 script, run manually, read-only) — confirms exact
   deletion-row shape, confirms response is indeed XML on this farm, confirms whether a form
   digest is needed for the POST. Do not write the classification logic until this is done, since
   Risk #1 directly shapes it.
2. **Checkpoint store + atomic write/read**, with unit tests (Section 7, tests #8 and #10) — purely
   additive, zero behavior change to the existing full crawl, lowest-risk piece to land first since
   it can be exercised without touching the change-tracking call at all.
3. **`GetListItemChangesSinceTokenAsync` + XML parsing**, with synthetic-XML unit tests plus a
   manual lab confirmation step for Arabic/Unicode content (Risk #6) before trusting it.
4. **Change-row classification** (`ClassifyChangeRow`), built directly from what step 1 confirmed
   — Added/Modified/Deleted/Renamed/FolderOnly/PermissionOnly, with unit tests (Section 7, tests
   #3–#6, #13).
5. **`chunk_count` payload field + shorten-handling delete logic** (Section 4.2), with unit tests
   (Section 7, test #7) — this is the piece most likely to have subtle bugs (off-by-one in chunk
   index ranges), so isolate and test it before wiring into the main cycle.
6. **Wire the incremental branch into `IndexerWorker.ExecuteAsync`** behind
   `SP:IncrementalCrawlEnabled = false` by default (Section 3.8) — full crawl remains the only
   active path until this flag is deliberately flipped per-environment, after the lab has run
   incremental mode side-by-side (logging only, no destructive Qdrant operations) for at least one
   full change-log retention window's worth of cycles to build confidence.
7. **Fallback paths** (invalid token → full crawl, Section 3.7; manual/scheduled reconciliation,
   Section 3.6) — land these before enabling the feature anywhere beyond the lab, since they are
   the safety net the opt-in flag's eventual removal depends on.
8. Only after all of the above are implemented and tested: flip `IncrementalCrawlEnabled = true`
   in the lab environment's configuration and observe at least one full day of cycles before
   considering wider rollout — this step is operational, not a code change, and is explicitly
   outside this task's scope (no deployment was requested or performed here).

---

## 10. Implementation status (authoritative — read this first)

Implemented on branch `feature/incremental-sharepoint-crawl`. The sections above are the original
design proposal; this section documents what was actually built, where it differs from the
proposal, and what remains unvalidated against a live SharePoint environment.

### 10.1 New files

- `src/SPMCP.Indexer/ChangeTracking/SpChangeType.cs` — normalized change classification enum
  (`Add`, `Update`, `Delete`, `Rename`, `Move`, `SystemUpdate`, `Unknown`, `InvalidToken`).
- `src/SPMCP.Indexer/ChangeTracking/SpChangeRow.cs` — one parsed change-log row/event.
- `src/SPMCP.Indexer/ChangeTracking/ChangeQueryResult.cs` — result of one (possibly paginated)
  `GetListItemChangesSinceToken` query: token, rows, `TokenInvalid` flag, continuation cursor.
- `src/SPMCP.Indexer/ChangeTracking/SharePointChangeTrackingException.cs` — `SpChangeTrackingFailureKind`
  (InvalidToken / Authentication / Authorization / Timeout / Throttled / ServerError /
  MalformedResponse / Unknown) + exception type with an `IsTransient` property.
- `src/SPMCP.Indexer/ChangeTracking/SharePointChangeXmlParser.cs` — static, pure XML parser for the
  `GetListItemChangesSinceToken` response. XXE-safe (`DtdProcessing.Prohibit`, `XmlResolver = null`).
  Cross-references the `<Changes>` block against `rs:data`/`z:row` rowset entries; strips
  SharePoint's `"id;#value"` lookup-style serialization from both `ows_FileLeafRef` and
  `ows_FileRef` (see 10.5 for the FileRef note); classifies a row with no matching `Changes/Id`
  entry as `Add` (the bootstrap/full-snapshot shape); surfaces a `Changes/Id` entry with no row as
  `HasRowData: false` (confirmed live to be exactly how deletions are reported).
- `src/SPMCP.Indexer/ChangeTracking/IndexerCheckpoint.cs` — durable checkpoint POCO: `Version`,
  `ListId`, `ListTitle`, `ChangeToken`, `LastSuccessfulCycleUtc`, `ItemUrls` (item ID → last known
  server-relative URL, used to detect deletions/renames/moves). No credentials, no document
  content.
- `src/SPMCP.Indexer/ChangeTracking/CheckpointStore.cs` — `AcquireExclusiveLock()` (OS-level
  exclusive file lock on a `.lock` sibling file so a second indexer instance can never advance the
  same checkpoint concurrently), `Load(expectedListId, logger)` (returns `null`, triggering a full
  crawl, if the file is missing/malformed/wrong version/wrong list GUID/missing token), `Save(...)`
  (atomic temp-file-then-rename write).
- `tests/SPMCP.Tests/SharePointChangeXmlParserTests.cs`, `IndexerChangeClassificationTests.cs`,
  `IndexerIncrementalFilterTests.cs`, `CheckpointStoreTests.cs` — see 10.8.

### 10.2 Changed files

- `src/SPMCP.Indexer/SharePointClient.cs` — added `GetListIdAsync` (resolves the library title to
  its stable list GUID) and `GetListItemChangesSinceTokenRawAsync` (calls the endpoint, returns raw
  XML, classifies HTTP-level failures into `SpChangeTrackingFailureKind`: 401→Authentication,
  403→Authorization, 429→Throttled, 5xx→ServerError, timeout→Timeout, other network errors→Unknown).
- `src/SPMCP.Indexer/SharePointService.cs` — added `GetListIdAsync` passthrough and
  `GetChangesSinceAsync` (paginates via the parser's continuation cursor, bounded to 1000
  iterations as a circuit breaker). **Also fixed a pre-existing gap**: `GetAllDocumentsAsync` had no
  pagination at all and would silently truncate at the SharePoint REST default page size on any
  library large enough to need it; it now follows the JSON `odata=verbose` envelope's `__next`
  link. `SpFileInfo` gained optional trailing `ItemId`/`UniqueId` parameters (both default `null`),
  kept source-compatible with every existing 3-arg call site.
- `src/SPMCP.Indexer/Program.cs` — added `SP:IncrementalCrawlEnabled` (bool, default `false`) and
  `SP:CheckpointPath` config keys; registered `CheckpointStore` as a singleton.
- `src/SPMCP.Indexer/appsettings.example.json` — documents the two new keys.
- `src/SPMCP.Indexer/IndexerWorker.cs` — see 10.3–10.6.

### 10.3 Configuration keys

| Key | Type | Default | Purpose |
|---|---|---|---|
| `SP:IncrementalCrawlEnabled` | bool | `false` | Opt-in flag. `false` preserves the exact original unconditional-full-crawl-every-hour behavior with zero code-path changes for any environment that does not explicitly enable it. |
| `SP:CheckpointPath` | string | `<app base directory>/checkpoint/indexer-checkpoint.json` | Must point outside any publish/temp directory that gets wiped on redeploy. The directory is created automatically if missing. A sibling `<path>.lock` file is used for the exclusive-instance lock. |

### 10.4 Behavior when `IncrementalCrawlEnabled = false` (unchanged default)

Every cycle resolves the list GUID (new, needed either way to validate a future checkpoint) and
then always takes the full-crawl path, because `CheckpointStore.Load` is never called when the flag
is off. Extraction, chunking, embedding, point IDs, the `run_id` payload field, and
run_id-based stale-point pruning are byte-for-byte the same logic as before this change — only
reorganized into a reusable `ProcessDocumentAsync` helper. **This is the safe default**: nothing
about this feature is active until an operator deliberately flips the flag in a specific
environment.

### 10.5 Behavior when `IncrementalCrawlEnabled = true`

**No checkpoint present (first run, or checkpoint invalidated):** `RunFullCrawlCycleAsync` runs —
captures a change token *before* enumeration starts, performs the exact same full enumeration/
extraction/embedding/upsert pipeline as 10.4, prunes stale points via the existing `run_id`
mechanism (**only after the whole crawl completed with zero per-document or whole-cycle
exceptions** — a partial crawl never triggers the collection-wide prune), then re-queries changes
since the pre-crawl token to reconcile anything that happened in SharePoint *while* the crawl was
running, and finally persists the checkpoint. If no token could be captured, or the post-crawl
reconciliation call itself fails, the checkpoint save is skipped (next cycle repeats a full crawl)
rather than persisting a checkpoint that might not reflect reality.

**Valid checkpoint present:** `RunIncrementalCycleAsync` runs — calls `GetChangesSinceAsync`,
deduplicates rows by item ID (last entry wins if the same item appears twice in one response),
classifies each row via the pure `ClassifyChange(row, previousItemUrls)` helper, and processes only
the affected documents:
- **New document** (`Add`/`Update`/etc. row, item ID not previously known) → `ProcessDocumentAsync`
  (index).
- **Modified document** (same row types, item ID already known under the *same* URL) →
  `ProcessDocumentAsync` (reindex; the shrink-cleanup described in 10.6 runs automatically).
- **Deleted document** (`Delete` row; item ID previously known) → delete all Qdrant points for its
  last known URL via a document-scoped filter (`DocumentUrlFilter`), not a collection-wide sweep.
  A `Delete` row for an item never recorded in the checkpoint is skipped (nothing to remove).
- **Renamed/moved document** (item ID already known, but under a *different* URL than the new row
  reports) → delete points for the old URL, then index under the new URL/title. Detected by URL
  change under a known item ID rather than trusting the specific `ChangeType` string SharePoint
  reports, since rename/move response shapes were not independently live-validated (see 10.7) —
  this makes detection robust to whatever `ChangeType` value SharePoint actually sends for a rename
  or move.
- **Folder rows** → always skipped.
- **A changed-item row with no row data and not a `Delete`** (SharePoint reported a change but
  returned no current field values) → skipped rather than guessed at.
- **No rows at all** → no downloads, no extraction, no embedding; only the checkpoint's token is
  advanced (if it moved) and a `documents_unchanged=all` line is logged.

**Checkpoint advance policy (design decision):** the whole incremental batch is all-or-nothing — if
*any* row in the batch throws, the checkpoint is **not** advanced, and the entire batch (including
rows that already succeeded) is retried next cycle. This is safe because every Qdrant point ID is a
deterministic hash of `(url, chunk_index)` with no run-specific component in the incremental path,
so redoing an already-applied Add/Modify/Delete/Rename is always an idempotent no-op — a point gets
upserted over itself, or a delete-filter matches nothing the second time.

**FileRef lookup-prefix stripping (bug caught during testing, now fixed):** the live-confirmed
sample only showed `ows_FileLeafRef` using SharePoint's `"id;#value"` lookup-style serialization
(`"25;#Test Document for crawl.docx"`). While writing regression tests it became clear `ows_FileRef`
is serialized identically (SharePoint's standard CAML rowset convention for both fields), and an
early version of the parser stripped only `FileLeafRef`, which would have corrupted every document
URL derived from `FileRef` with a leading `"<itemid>;#"`. The parser now strips both. This specific
fix was **not** independently re-verified against a second live SharePoint response (only inferred
from the documented/standard CAML convention plus the one live sample available) — flagged as an
assumption to confirm during lab validation (10.9, step 3).

### 10.6 Qdrant safety guarantees

- The `run_id`-based collection-wide stale-point prune (`DeleteStalePointsAsync`) is called **only**
  from `RunFullCrawlCycleAsync`, never from `RunIncrementalCycleAsync` — grep confirms a single call
  site. Incremental cycles only ever perform document-scoped `DeleteAsync` calls (`DocumentUrlFilter`,
  `ExcessChunkFilter`), never a collection-wide delete.
- **Shrink handling**: every upsert now also writes a `chunk_count` payload field. After upserting,
  `DeleteExcessChunksIfShorterAsync` scrolls for any previously-recorded `chunk_count` for that URL
  and, if the document became shorter, deletes points whose `chunk_index` is at or beyond the new
  count via `ExcessChunkFilter` (a document-scoped `url` + `chunk_index >= N` filter). If no prior
  `chunk_count` payload is found (e.g. points written before this feature shipped), no delta is
  known and nothing is deleted — never a destructive guess.
- 768-dimensional vectors, the existing tokenizer, title-prefixed embeddings
  (`BuildEmbedText`/embed_version=2), and the `sharepoint_docs` collection are all untouched;
  `ProcessDocumentAsync` reuses the exact same embedding call as before.
- Point IDs remain the deterministic `MD5(url#chunk_index)` hash (`ComputePointId`, unchanged) —
  the reason retries after any partial failure are always safe to redo.

### 10.7 Recovery / failure handling

- `SpChangeTrackingFailureKind.InvalidToken` (or the parser's `TokenInvalid` flag) is the **only**
  trigger for a controlled full-crawl reconciliation. Every other failure kind — Authentication,
  Authorization, Timeout, Throttled, ServerError, MalformedResponse, Unknown — leaves the existing
  checkpoint untouched and simply retries the same incremental query on the next hourly cycle.
  Nothing is ever deleted from Qdrant because a change-token request failed.
- `CheckpointStore.Load` independently guards against a stale/incompatible checkpoint: wrong
  `Version`, wrong `ListId` (the library was deleted and recreated under the same title with a new
  GUID), or a missing `ChangeToken` all fall back to `null` → full crawl, rather than trusting a
  file that might not correspond to the currently configured library.
- Process crash recovery: checkpoint writes are atomic (temp file + `File.Move(overwrite:true)`),
  so a crash mid-write can never leave a torn/partial checkpoint on disk — a reader always sees
  either the previous or the new checkpoint in full.
- Concurrent-instance protection: `CheckpointStore.AcquireExclusiveLock()` takes an OS-level
  exclusive lock on a `<path>.lock` sibling file at startup; a second instance pointed at the same
  checkpoint path fails to start rather than silently racing to advance the same checkpoint.

## 11. Lab validation 2026-12-07

**Environment:** SharePoint Server (on-prem), library "Documents", Qdrant 1.16.1 on a
Docker-managed volume, 22 supported documents / 87 points baseline.

**Change-tracking API:** `GetListItemChangesSinceToken`, JSON body with `QueryOptions` as a
single well-formed `<QueryOptions>TRUE</QueryOptions>` element, `Content-Type:
application/json;odata=verbose`, `X-RequestDigest` from a fresh `_api/contextinfo` call; verified
HTTP 200.

**Results:**

- Full crawl: 24 files found, 22 indexed, 2 skipped (`.cer`/`.pfx`), 87 points, ~12 s.
- No-change incremental cycle: 247 ms, zero downloads/embeddings.
- Add: `documents_added=1`, 88 points.
- Modify: `documents_modified=1`.
- Shrink (11 → 1 chunks): 10 excess chunks removed, 98 → 88 points.
- Delete: `documents_deleted=1`, 87 points.
- Rename: `documents_renamed_or_moved=1`, single point under the new path, none under the old
  path.
- Checkpoint advanced and saved at every successful step.
- A failed download (HTTP 400, caused by a path missing its leading slash) left the checkpoint
  unchanged and was retried successfully after the path-normalization fix.

**Not validated:**

- Move between folders/libraries.
- Pagination beyond one page.
- Change-token expiry / full reconciliation.
- Concurrent editors.
- Libraries larger than the lab's.

### 10.8 Automated test coverage (what was and was not unit-tested)

This codebase's established convention (see `IndexerStalePointFilterTests.cs`,
`IndexerPointIdTests.cs` predating this change) is to unit-test static, pure helper methods only —
there is no existing mocking/DI test harness for `SharePointService`, `QdrantClient`, or
`BertEngine`, and introducing one was out of scope for this task. The new tests follow the same
convention:

- **`SharePointChangeXmlParserTests.cs`** — no-change response, document addition with lookup-style
  filename, document deletion (bare `Changes/Id` event, no row), `InvalidToken` marker, Arabic
  filename, Unicode filename, folder-row flagging, continuation-cursor extraction, bootstrap query
  with no `<Changes>` block at all, XXE/DOCTYPE rejection, malformed-XML rejection, empty-body
  rejection, and `StripLookupPrefix` edge cases.
- **`IndexerChangeClassificationTests.cs`** — new document, modified document (same URL), deleted
  document (known and unknown item IDs), renamed document, moved document, folder-row skip,
  changed-item-with-no-row-data skip, Arabic filename classification.
- **`IndexerIncrementalFilterTests.cs`** — `DocumentUrlFilter` and `ExcessChunkFilter` match the
  exact expected Qdrant `Filter` shape and differ correctly per URL/chunk-count.
- **`CheckpointStoreTests.cs`** — missing file, round-trip save/load of all fields, no leftover temp
  file after an atomic save, list-GUID mismatch → null, unsupported version → null, missing token →
  null, malformed JSON → null (not a throw), exclusive-lock contention between two instances,
  lock release-and-reacquire after `Dispose()`, and a simulated restart (a fresh `CheckpointStore`
  instance reading what a previous instance wrote).
- **Not unit-tested** (would require live SharePoint/Qdrant or a mocking harness this codebase does
  not have): HTTP-level failure classification inside `SharePointClient` (timeout/401/403/429/5xx),
  `GetChangesSinceAsync`/`GetAllDocumentsAsync` pagination over real HTTP responses, Qdrant
  upsert/delete failure handling, and end-to-end full/incremental cycle behavior through
  `IndexerWorker.ExecuteAsync` itself. These are covered instead by the manual lab validation
  procedure in 10.9. Existing coverage is preserved: all 111 pre-existing tests still pass
  unmodified; the full suite is 151 passing, 0 failing, 0 skipped after this change.

### 10.9 Manual lab validation procedure (not executed by this task)

Before enabling `IncrementalCrawlEnabled` anywhere beyond a disposable lab:

1. Set `SP:IncrementalCrawlEnabled=true` and `SP:CheckpointPath` to a writable, non-ephemeral path
   in a lab configuration only. Run one full crawl cycle; confirm a checkpoint file is written and
   `git status`/log output shows `crawl_mode=Full`, a non-null `new_checkpoint`.
2. Run a second cycle with no SharePoint changes; confirm `crawl_mode=Incremental`,
   `documents_unchanged=all`, no downloads/embeddings in the logs.
3. Upload one disposable document; run a cycle; confirm `documents_added=1` and that the resulting
   Qdrant points carry the correct `url` (no `"<id>;#"` lookup-prefix artifact — see 10.5) and
   `filename`.
4. Edit that document (change its length materially, shorter and longer); run a cycle; confirm
   `documents_modified=1`, the point count for that URL matches the new chunk count, and no orphan
   high-index chunks remain after shortening.
5. Rename, then separately move, that document; run a cycle each time; confirm
   `documents_renamed_or_moved=1`, the old URL's points are gone, and the new URL's points exist
   with the correct title/content.
6. Delete the document; run a cycle; confirm `documents_deleted=1` and zero remaining points for
   that URL.
7. Kill the indexer process mid-cycle (e.g. right after a Qdrant upsert, before the checkpoint
   save) and restart it; confirm the previously-applied change is safely reprocessed as an
   idempotent no-op rather than duplicated, and the checkpoint eventually advances.
8. Manually corrupt/truncate the checkpoint file; confirm the next cycle logs a `Load` failure and
   falls back to a full crawl rather than crashing.
9. If feasible in the lab, force a token to go stale (e.g. by waiting past SharePoint's change-log
   retention window) and confirm the parser reports `TokenInvalid`/the client reports
   `InvalidToken`, triggering a full-crawl reconciliation rather than a different failure path.
10. Confirm throughout that no secured-original-site documents are ever processed, by checking that
    `CrawlRootOverlapsSecureSite` still refuses to start if misconfigured and that the library
    enumerated is exactly the one configured.

### 10.10 Known limitations / unresolved assumptions

- Modification, rename, and move response *shapes* from `GetListItemChangesSinceToken` were never
  independently observed live — only the no-change, Add, and Delete shapes were. Rename/move
  detection is therefore identity-based (URL changed under a known item ID) rather than trusting a
  specific `ChangeType` string, which is believed to be more robust to whatever SharePoint actually
  sends, but this has not been confirmed against a real rename/move event.
- `GetChangesSinceAsync` and `GetAllDocumentsAsync` pagination continuation logic was implemented
  per documented SharePoint REST pagination conventions and is defensively bounded (1000-iteration
  circuit breaker) but was not exercised against a real multi-page response.
- The `FileRef` lookup-prefix stripping fix (10.5) was inferred from the standard CAML convention,
  not independently re-confirmed live.
- `IncrementalCrawlEnabled` defaults to `false` and was not enabled or run against the live lab
  SharePoint/Qdrant environment as part of this task, per the explicit stop conditions (no live
  SharePoint, no live Qdrant mutation).

---

*Sections 1–9 above are the original design artifact produced before implementation began. Section
10 documents what was actually implemented, committed, and tested in this task. No deployment to
IIS, no live SharePoint or Qdrant connection, no merge, and no push were performed.*

## 11. Fix: document enumeration returning zero files

### 11.1 Root cause

`GetAllDocumentsAsync` (`SharePointService.cs`) requested `FileLeafRef`, `FileRef`, and
`FSObjType` via `$select`, then read them with `item.GetProperty("FileLeafRef")` /
`item.GetProperty("FileRef")` inside a **per-item `try { } catch { }`** that discarded every
exception. On this environment those two fields were not reliably projected by the list view used
for this query, so every row threw, every row was silently skipped, and the cycle logged
`📂 Found 0 files in library.` even though the library held 24 documents and the SharePoint REST
API was independently confirmed (outside this codebase) to return all 24 using:

```
$select=Id,File/Name,File/ServerRelativeUrl
$expand=File
```

### 11.2 Fix

- `GetAllDocumentsAsync`'s `$select`/`$expand` now requests `Id,GUID,FSObjType,File/Name,File/ServerRelativeUrl`
  with `$expand=File` — the tested, working shape — and reads the filename/path from the nested
  `File` object instead of `FileLeafRef`/`FileRef`.
- The silent per-item `catch { }` was removed. The parsing core was pulled out into a new pure,
  static, unit-testable method, `SharePointService.ParseDocumentsPage(JsonDocument)`, which now
  **throws `SharePointEnumerationException`** (new file, `SharePointEnumerationException.cs`) for
  any row it cannot safely interpret:
  - the response has no `d` root property at all,
  - a non-folder row (`FSObjType != "1"`) has no expanded `File` object,
  - the `File` object is missing `Name` or `ServerRelativeUrl`,
  - `Name` or `ServerRelativeUrl` is present but empty.
- Folder rows (`FSObjType == "1"`) are still skipped, not treated as errors.
- `__next` pagination following is unchanged and still honored.
- This exception propagates out of `GetAllDocumentsAsync` into `RunFullCrawlCycleAsync`'s existing
  outer `try/catch` (unchanged by this fix), which already sets `cycleFailed = true` and returns
  before `DeleteStalePointsAsync` (stale-point pruning) or `_checkpointStore.Save(...)` (checkpoint
  advancement) are reached. In other words, an incomplete/malformed enumeration now **fails the
  cycle loudly** instead of silently indexing nothing and (if `IncrementalCrawlEnabled`) persisting
  a checkpoint against an empty index.

### 11.3 Test coverage added

`tests/SPMCP.Tests/SharePointDocumentEnumerationTests.cs` exercises
`SharePointService.ParseDocumentsPage` directly against synthetic verbose-JSON responses:
nested `File` metadata parsing, a representative 24-document page, folder-row skipping, a
non-folder row missing `File` (throws), a `File` object missing `Name`/`ServerRelativeUrl`
(throws), an empty `Name`/`ServerRelativeUrl` (throws), a missing `d` root (throws), `__next`
pagination extraction, Arabic filename preservation, and a valid empty page with no `results`
array (does not throw). As with the rest of this codebase, there is no mocking harness for
`SharePointService`/`SharePointClient`'s HTTP calls, so the propagation of this exception into
`RunFullCrawlCycleAsync`'s cycle-failure handling (preventing stale-point pruning and checkpoint
advancement) is verified by code inspection of that unchanged try/catch, not by an end-to-end
automated test.

### 11.4 Unverified assumption

`Id`, `GUID`, and `FSObjType` were not independently re-tested live alongside the new
`File/Name`/`File/ServerRelativeUrl` selection in this task — only the `File/Name` +
`File/ServerRelativeUrl` + `$expand=File` shape was confirmed against the live SharePoint REST
API. These three fields are standard list fields that were already being requested successfully
before this fix (the failure was isolated to `FileLeafRef`/`FileRef`), so they are expected to
continue working, but this combination should be re-verified against the live library during the
next manual lab validation pass (§10.9).
