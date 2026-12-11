# Architecture

This document describes the components that actually exist in this repository, with file
references, so every claim here can be checked against source. For a high-level picture, see the
diagram in the root [README.md](../README.md#architecture).

## Processes

Dalila is two independent .NET 8 processes. They do not call each other directly; they
communicate only indirectly, through the SharePoint site they both talk to and the Qdrant
collection they both read/write.

### `SPMCP.Server` (`src/SPMCP.Server/Program.cs`)

An ASP.NET Core minimal-API application, deployed under IIS in the lab. Everything — options
classes, services, MCP tools, and endpoint registration — lives in a single `Program.cs`. Main
pieces:

- **Authentication** (lines ~1–104): two schemes registered via `Microsoft.Identity.Web` —
  a `JwtBearer` scheme guarding `/mcp/stream` behind the `McpUser` authorization policy, and a
  cookie/OIDC scheme for the interactive `/secure-view` sign-in flow. `TokenValidationRules`
  (see `tests/SPMCP.Tests/TokenValidationRulesTests.cs`) requires an `oid` claim, rejects tokens
  where `idtyp == "app"` (app-only/client-credential tokens), and requires the `access_as_user`
  scope.
- **`CallerContext` / `ICallerContextProvider` / `CallerContextProvider`** — resolves the
  authenticated request's `oid` and UPN into a `CallerContext` passed down into retrieval and
  download authorization checks.
- **`ConfigLoginNameMapper` (`ILoginNameMapper`)** — maps a caller's Entra UPN to an on-premises
  SharePoint login name using a configured `UpnDomainToNetbios` table; returns `null` (fail
  closed) for an unmapped domain.
- **`SharePointService` / `SharePointClient`** — REST calls to SharePoint: KQL search, file
  download, and `GetUserEffectivePermissions`-based permission checks (`UserCanReadAsync`, two
  overloads — one for the retrieval/crawl site, one for the secure site).
- **`BasePermissionsParser`** — parses the `High`/`Low` permission mask bits returned by
  SharePoint and exposes a `CanViewListItems`-style check used as the "can read content" signal.
- **`BertEngine`** — loads the same mBERT ONNX model used by the indexer and embeds the incoming
  query text at retrieval time (see [MODEL.md](MODEL.md)).
- **`RetrievalService` / `RetrievalAuthorizationFilter` / `DocumentIdentityResolver`** — runs the
  hybrid SharePoint KQL + Qdrant search, resolves each candidate to a canonical document
  identity, filters candidates through `UserCanReadAsync` for the calling user
  (`FilterAuthorizedAsync`), and selects a diverse set of passages (`SelectDiversePassages`,
  capped at 2 chunks per file) before returning them.
- **`SecureLinkService` / `SecureViewAccess`** — stores extracted/contextual text for a
  `sp_reveal_original` call keyed by a generated ID and bound to the caller's `oid`; the
  `/secure-view/{id}` endpoint calls `TryAuthorizeAndConsume`, which checks the current caller's
  `oid` against the stored owner and removes the entry on success (single use).
- **`SharePointLocationGuard`** — validates and canonicalizes a document path before it is used
  to build a SharePoint REST URL, rejecting malformed paths, traversal attempts, unexpected
  hosts, and paths inside the secured site.
- **MCP tools (`SharePointTools` class)** — `sp_retrieve`, `sp_reveal_original`, `sp_download`,
  `sp_list_files`, `sp_diag`, registered against the MCP server and reachable over `/mcp/stream`.
- **`synonyms.json`** — a small English/Arabizi term-expansion table consulted by the keyword
  search path to bridge transliterated Arabic terms (e.g. `agaza` → "leave").

### `SPMCP.Indexer` (`src/SPMCP.Indexer/IndexerWorker.cs` and supporting files)

A `BackgroundService` that runs as its own process and loops once an hour
(`Task.Delay(TimeSpan.FromHours(1), stoppingToken)` in `ExecuteAsync`) — there is no separate
scheduler; the hourly loop is the indexer's own schedule. Main pieces:

- **`CrawlRootOverlapsSecureSite`** — a startup guard that refuses to run if the crawl root
  (`SP:SiteUrl`) is equal to, or nested inside, the secured site (`SP:SecureSiteUrl`).
- **`GetAllDocumentsAsync` (full crawl)** and the **incremental change handler** (behind
  `SP:IncrementalCrawlEnabled`, using `GetListItemChangesSinceToken` and `CheckpointStore`) —
  two document-enumeration paths; both apply a per-document runtime safeguard that skips any
  document whose server-relative path starts with the secure site's server-relative path,
  independent of the startup-level guard above.
- **`FileTextExtractor`** — extracts text from `.docx`, `.pdf`, `.xlsx`, and `.pptx` files.
- **`BertEngine`** — the same mBERT ONNX model and tokenizer settings as the server, used here to
  embed each extracted chunk (with `BuildEmbedText` prefixing the file's title stem onto the
  chunk text, `embed_version 2`).
- **`ComputePointId`** — derives a deterministic Qdrant point ID as an MD5 hash of
  `{serverRelativeUrl}#{chunkIndex}`, so re-crawling a document upserts over its existing points
  instead of duplicating them.
- **`DocumentUrlFilter` / `ExcessChunkFilter`** — Qdrant filters used to prune excess chunks when
  a document shrinks, and (on full crawls only) to prune points for documents no longer present.
- **`CheckpointStore`** — persists the incremental-crawl change token to `SP:CheckpointPath`
  (default `C:\SPMCPData\indexer-checkpoint.json`) with an exclusive file lock and atomic writes;
  the checkpoint only advances after a cycle completes with zero parse failures and zero download
  failures.

## Shared state

- **Qdrant collection `sharepoint_docs`** — 768-dimensional, Cosine-distance vectors, one point
  per chunk, payload including `url`, `chunk_index`, `chunk_count`, and the chunk's extracted
  text. Both processes talk to the same collection; only the indexer writes to it, the server
  only queries it.
- **The mBERT ONNX model and `vocab.txt`** — the identical model file is used by both processes
  (confirmed by matching SHA-256 hash, see [MODEL.md](MODEL.md)); it is not included in this
  repository and must be supplied separately (see the root
  [README.md Getting started](../README.md#getting-started) section).

## What is *not* part of this architecture

- There is no message queue, cache layer, or separate database beyond Qdrant and SharePoint
  itself.
- There is no container orchestration in this repository — `docker/` exists as a placeholder for
  Qdrant/Docker configuration but currently contains no docker-compose file; see
  [DEPLOYMENT.md](DEPLOYMENT.md).
- There is no automated content-classification or redaction engine; see
  [SECURITY.md](SECURITY.md) and the root README's
  [Security and data protection](../README.md#security-and-data-protection) section for what the
  "redacted content retrieval" capability does and does not do today.
