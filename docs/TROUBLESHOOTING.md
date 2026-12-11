# Troubleshooting

Operational issues observed in the lab, with their root cause and fix. For design-level detail on
the incremental crawl behavior referenced here, see
[INCREMENTAL_CRAWL_DESIGN.md](INCREMENTAL_CRAWL_DESIGN.md).

## `GetListItemChangesSinceToken` returns HTTP 400 or 500

Symptom: the indexer's incremental-crawl change-token request fails, while the same request body
sent manually (e.g. from PowerShell) returns HTTP 200.

Causes found and fixed in this repository's history:

- **Wrong Content-Type.** The request must be sent with `Content-Type:
  application/json;odata=verbose` — not left as the default from `StringContent`'s media-type
  constructor argument, which drops the `odata` parameter. Build the request with
  `new StringContent(json, Encoding.UTF8)` and then set
  `content.Headers.ContentType = MediaTypeHeaderValue.Parse("application/json;odata=verbose")`
  explicitly.
- **Malformed `QueryOptions` value.** `QueryOptions` must be emitted as a single, well-formed
  `<QueryOptions>...</QueryOptions>` XML element (literally the string, inside the JSON body) —
  not a bare `"TRUE"` string, and not double-wrapped in the paging code path. See
  `GetListItemChangesSinceTokenRequestTests.cs` for the exact expected body in both the no-paging
  and paging cases.
- **Stale `X-RequestDigest`.** The digest must come from a fresh `POST _api/contextinfo` call
  immediately before the change-token request, not a cached/reused value.

If you still see a non-2xx response, the response body is logged (truncated to 500 characters) at
Warning — check the log for the actual SharePoint error text rather than guessing from the status
code alone.

## Document parsing throws `InvalidOperationException: requires String but target is Number`

Symptom: `SharePointService.ParseDocumentsPage` throws while parsing a verbose-JSON SharePoint
response.

Cause: SharePoint's verbose JSON can represent `Id`, `FSObjType`, and `GUID` as either JSON
numbers or JSON strings depending on context; calling `.GetString()` unconditionally on a numeric
`JsonElement` throws. The fix is to check `ValueKind` and use `TryGetInt32`/`TryGetInt64` for
numeric-capable properties, and to treat `FSObjType` as "folder" for either `Number 1` or
`String "1"`. A row that still cannot be parsed is logged at Warning with only the item `Id` (no
content) and counted as `documents_parse_failed`; a non-zero parse-failed count marks the cycle
incomplete (no checkpoint advance, no stale-prune), exactly like the existing exception-based
safeguard.

## Incremental download fails with HTTP 400 on a path from change tracking

Symptom: `GetFileByServerRelativeUrl` returns HTTP 400 for a document discovered via
`GetListItemChangesSinceToken`, while the same document downloads fine via a full crawl.

Cause: the change-row parser produced a server-relative path without its leading slash (e.g.
`Shared Documents/Test Document for crawl.docx` instead of
`/Shared Documents/Test Document for crawl.docx`). Document paths are now normalized to a single
canonical, single-leading-slash server-relative form at the boundary where a change row becomes a
document identity, before any download or permission check uses it. Malformed paths, traversal
attempts, unexpected hosts, and paths inside the secured site are rejected rather than normalized.
A failed download never advances the checkpoint, so it is retried on the next cycle.

## Indexer won't start: "crawl root overlaps secure site"

Cause: `CrawlRootOverlapsSecureSite` returns `true` only when `SP:SiteUrl` is equal to, or nested
inside, `SP:SecureSiteUrl`. If you see this at startup, your crawl root is actually configured
inside the site you intended to protect — this is a real misconfiguration, not a false positive
for the normal "root site collection + secured `/sites/...` subsite" topology (that layout does
**not** trigger this guard).

## Qdrant collection has a corrupted payload index

Observed in the lab when Qdrant's data directory was a **Windows bind mount**. Use a
Docker-managed volume for Qdrant's storage instead; see [DEPLOYMENT.md](DEPLOYMENT.md).

## A second indexer instance won't start

By design: a `.lock` file next to the checkpoint path prevents two indexer processes from racing
to advance the same checkpoint. Stop the other running instance, or confirm it has actually
exited, before starting a new one.

## Copilot Studio seems to rephrase or translate my question before it reaches `sp_retrieve`

Observed in the lab: Copilot Studio's orchestrator can rewrite tool arguments before calling an
MCP tool. The `sp_retrieve` tool description should instruct verbatim pass-through of the
`question` parameter, and `topPassages` should be set to 10 — see
[LAB_VALIDATION.md](LAB_VALIDATION.md) for the context this was observed in.
