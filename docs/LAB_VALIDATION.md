# Lab Validation

This document consolidates what has actually been exercised end-to-end in the lab, as opposed to
what is merely implemented and unit-tested. See [docs/ARCHITECTURE.md](ARCHITECTURE.md) and the
root [README.md Technical capabilities](../README.md#technical-capabilities) table for the
implemented/unit-tested/lab-validated distinction per capability.

## Lab environment

- SharePoint Server (on-premises, Subscription Edition) — not SharePoint Online/Microsoft 365.
- Document library "Documents", root site collection.
- Qdrant 1.16.1, running on a Docker-managed volume.
- Baseline: 22 supported documents / 87 Qdrant points.

## Full and incremental crawl (2026-12-07)

From [INCREMENTAL_CRAWL_DESIGN.md §11](INCREMENTAL_CRAWL_DESIGN.md):

- **Change-tracking API**: `GetListItemChangesSinceToken`, JSON body with `QueryOptions` as a
  single well-formed `<QueryOptions>TRUE</QueryOptions>` element, `Content-Type:
  application/json;odata=verbose`, with a fresh `X-RequestDigest` — verified HTTP 200.
- **Full crawl**: 24 files found, 22 indexed (2 skipped — `.cer`/`.pfx`, unsupported/non-document
  types), 87 points, ~12 seconds.
- **No-change incremental cycle**: 247 ms, zero downloads, zero embeddings.
- **Add**: `documents_added = 1`, 88 points.
- **Modify**: `documents_modified = 1`.
- **Shrink**: a document going from 11 chunks to 1 chunk removed 10 excess chunks (98 → 88
  points).
- **Delete**: `documents_deleted = 1`, 87 points.
- **Rename**: `documents_renamed_or_moved = 1`, exactly one point under the new path, none
  remaining under the old path.
- **Checkpoint behavior**: the checkpoint advanced and was saved after every successful step
  above.
- **Failure handling**: a download that failed with HTTP 400 (caused by a server-relative path
  missing its leading slash, since fixed) left the checkpoint unchanged and was retried
  successfully after the fix.

## Multilingual retrieval (2026-12-06)

From [MODEL.md](MODEL.md), validated on the then-current 87-point collection using the
cased mBERT tokenizer with explicit `[CLS]`/`[SEP]` tokens:

- English query → English content.
- Arabic query → English content.
- Arabic query → Arabic content.
- Typo-tolerant Arabic queries.

## Secure reveal (2026-12-06)

From [MODEL.md](MODEL.md), validated with two Entra-Connect-synced users:

- Owner-bound: a link created for one user could not be consumed by another.
- Single-use: a second attempt to open an already-consumed link was rejected.
- Cross-user access attempts returned 403.
- A SharePoint permission deny on a trimmed file was observed and enforced, including for an
  unprivileged tenant admin account.

## Effective permissions REST shape

The `GetUserEffectivePermissions` REST shape and URL form used by `UserCanReadAsync` were
confirmed directly against the lab SharePoint environment (not just unit-tested against a mock).

## Operational note observed in the lab

Microsoft Copilot Studio's orchestrator may rephrase or translate tool arguments before calling
an MCP tool. The `sp_retrieve` tool's `question` parameter description was adjusted to instruct
verbatim pass-through of the user's question, and `topPassages` was set to 10, based on this
lab observation.

## Not validated

The following were explicitly **not** exercised in the lab and should be treated as open risk
before any production use:

- Moves between separate SharePoint libraries or site collections (only within-library rename was
  validated).
- Change-tracking pagination beyond a single page of results.
- Change-token expiry and the full-reconciliation recovery path.
- Concurrent editors modifying the same document during a crawl cycle.
- Libraries significantly larger than the lab's (24 files).
- The `sp_download` permission check end-to-end against a live SharePoint deny (it is
  unit-tested, see [SECURITY.md](SECURITY.md), but not separately confirmed against a live
  environment in the way the retrieval and reveal paths were).
