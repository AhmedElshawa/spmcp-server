<p align="center">
  <img src="docs/images/dalila-logo.png" alt="Dalila logo" width="128" />
</p>

# Dalila (دليلة)

**What if AI could help you access sensitive information without seeing the sensitive values?**

Dalila connects Microsoft Copilot Studio to on-premises SharePoint through MCP and a local
retrieval layer. It demonstrates how an AI agent can retrieve redacted business knowledge while
authorized users access protected originals through identity-bound secure links.

**AI finds. You decide who sees.**

*An open-source, lab-validated proof of concept for enterprise AI and controlled information
access.*

> **Project maturity:** Dalila is a **lab-validated proof of concept**, not a production-certified
> solution. See [Lab Validation and Limitations](#6-lab-validation-and-limitations) and
> [docs/LAB_VALIDATION.md](docs/LAB_VALIDATION.md) for exactly what has, and has not, been
> validated.

---

## See Dalila in Action

This demo uses **synthetic documents** written for a fictitious "Project Omega". No real
customer, financial, or personal data is used.

1. A user asks the Copilot Studio agent about a payment instruction.
2. Dalila retrieves the relevant passage from the indexed, pre-processed chunk text.
3. The sensitive financial values were removed during document preparation, so the model receives
   **redacted context, not the sensitive values** — Dalila does not strip them at answer time.
4. The user requests the original document; an authorized user receives an identity-bound,
   single-use secure link.
5. SharePoint permissions are checked — both before the redacted passage is returned and again
   before the secure link is issued — so the link only ever reaches someone who can already read
   that document in SharePoint.

https://github.com/user-attachments/assets/b6fa77cb-5259-4e5b-adea-19afefcdc629

**Original LinkedIn article:** ["Bringing Modern AI to On-Premises SharePoint: The Story Behind
Dalila (دليلة)"](https://www.linkedin.com/pulse/bringing-modern-ai-on-premises-sharepoint-story-behind-ahmed-elshawa-rol1e/)

No real secure-link URLs, tokens, banking details, or internal hostnames appear anywhere in this
repository.

---

## Table of contents

1. [What Dalila Does](#1-what-dalila-does)
2. [Architecture](#2-architecture)
3. [Security and Data Protection](#3-security-and-data-protection)
4. [Technical Capabilities](#4-technical-capabilities)
5. [Quick Start](#5-quick-start)
6. [Lab Validation and Limitations](#6-lab-validation-and-limitations)
7. [Roadmap](#7-roadmap)
8. [Articles and Resources](#8-articles-and-resources)
9. [Documentation Index](#9-documentation-index)

---

## 1. What Dalila Does

All of the capabilities below are implemented in the code in this repository (`src/SPMCP.Server`,
`src/SPMCP.Indexer`) and exercised by the automated test suite under `tests/SPMCP.Tests`. The
[Technical Capabilities](#4-technical-capabilities) table distinguishes what is implemented,
unit-tested, and lab-validated.

- **Copilot Studio integration through MCP** — the server exposes an MCP endpoint
  (`/mcp/stream`) and five tools a Copilot Studio agent calls as actions: `sp_retrieve`,
  `sp_reveal_original`, `sp_download`, `sp_list_files`, `sp_diag`.
- **On-premises SharePoint knowledge retrieval** — the indexer crawls a SharePoint Server
  (Subscription Edition) document library using a service account and extracts text from
  `.docx`, `.pdf`, `.xlsx`, and `.pptx` files.
- **Hybrid SharePoint KQL and Qdrant retrieval** — `sp_retrieve` combines SharePoint keyword
  search with Qdrant vector similarity search, merges and deduplicates results by document path,
  and selects a diverse set of passages so no single long document crowds out the rest.
- **Multilingual questions and retrieval** — chunks are embedded with a cased, multilingual BERT
  model (768 dimensions); a synonym table (`src/SPMCP.Server/synonyms.json`) also bridges common
  English/Arabizi terms (e.g. `agaza` → "leave") for keyword search.
- **Redacted content retrieval** — only indexed, pre-processed chunk text reaches the model, not
  an unrestricted dump of the source file. See [Security and Data Protection](#3-security-and-data-protection)
  for exactly what this does and does not guarantee.
- **Per-user SharePoint permission checks** — every retrieval candidate and every download is
  checked against the authenticated caller's own SharePoint effective permissions before its
  content is used.
- **Identity-bound, single-use secure links** — `sp_reveal_original` issues a link bound to the
  caller's object ID that can be opened exactly once.
- **Incremental crawling using SharePoint change tokens** — behind a configuration flag, the
  indexer can process only changed documents since the last cycle instead of re-crawling the
  entire library.
- **Targeted vector updates and deletion cleanup** — adds, edits, deletes, and renames update only
  the affected Qdrant points; a shrunk document has its excess chunks explicitly removed.

## 2. Architecture

![Dalila architecture: Copilot Studio agent calls the MCP server, which performs hybrid SharePoint/Qdrant retrieval with per-user permission checks before returning redacted content or a secure document link](docs/images/architecture-diagram.png)

*Conceptual overview of the end-to-end flow. The numbered steps above correspond to the
component breakdown below; see [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) for the
code-referenced detail.*

```
User
  │
  ▼
Microsoft Copilot Studio          (conversational agent; calls MCP tools as actions)
  │  MCP over HTTP (/mcp/stream), Entra ID delegated JWT bearer
  ▼
SPMCP.Server                      (ASP.NET Core, hosted under IIS)
  ├─ Entra ID authentication       JwtBearer for /mcp/stream, cookie/OIDC for /secure-view
  ├─ MCP tools                     sp_retrieve, sp_reveal_original, sp_download,
  │                                sp_list_files, sp_diag
  ├─ RetrievalService              hybrid search, per-user permission filtering,
  │                                per-file diversity selection
  ├─ SecureLinkService             owner-bound, single-use secure view links
  ├─ BertEngine                    mBERT ONNX embeddings for incoming queries
  └─ SharePointService/Client      REST calls under the service account, plus
                                   per-user effective-permission checks
  │
  ├──────────────► SharePoint Server (on-premises, Subscription Edition)
  │                 service-account crawl + per-user permission checks
  │
  └──────────────► Qdrant (vector database, collection "sharepoint_docs",
                     768-dim, Cosine distance)
                     ▲
                     │ upserts chunks + embeddings
                     │
               SPMCP.Indexer        (.NET background worker, separate process)
                ├─ Full crawl (default), or incremental crawl behind a
                │  configuration flag, using SharePoint change tokens and a
                │  persisted checkpoint
                ├─ FileTextExtractor   .docx / .pdf / .xlsx / .pptx extraction
                ├─ BertEngine          same mBERT ONNX model as the server
                └─ Deterministic point IDs so re-crawls upsert instead of
                   duplicating vectors
```

`SPMCP.Server` and `SPMCP.Indexer` are two independent .NET 8 processes. They do not call each
other directly — they share only the SharePoint site and the Qdrant collection. A full,
code-referenced component breakdown is in [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).

Copilot Studio and the underlying language model are Microsoft cloud services; only the
SharePoint crawl, Qdrant store, and MCP server shown above run on-premises/in the lab — **this
architecture is not entirely on-premises end to end.**

## 3. Security and Data Protection

Dalila enforces three distinct security boundaries, each backed by a separate check in the code:

1. **Permission check before a retrieved passage is returned** — every retrieval candidate is
   checked against the caller's own SharePoint effective permissions before its text is scored or
   returned.
2. **Permission check before a secure link is issued** — `sp_reveal_original` re-checks the
   caller's permission on the secure-site copy before creating any link.
3. **Identity and single-use validation when the link is opened** — `/secure-view/{id}` requires
   the opening caller's identity to match the link's owner and consumes the link on first
   successful access.

**What redaction means here:** sensitive values are removed from the synthetic demo documents
**during document preparation**, before indexing — this is a document-preparation process, not an
automatic, content-aware redaction engine. There is no content-classification or automatic
redaction logic in this repository today.

**What this does and does not claim:**

- Dalila does **not** claim all enterprise information is hidden from the LLM — only values
  removed during document preparation are kept out of the model's context; anything not redacted
  at preparation time is retrievable like any other indexed text.
- Dalila does **not** claim that all processing stays on-premises — see
  [Architecture](#2-architecture) above.
- Dalila does **not** claim Microsoft LLMs retain enterprise secrets, or that it provides a
  certified compliance solution.
- Lab validation does **not** prove production readiness — see
  [Lab Validation and Limitations](#6-lab-validation-and-limitations).
- Microsoft Purview sensitivity labeling and automated redaction are **planned, not
  implemented** — see [Roadmap](#7-roadmap).
- Microsoft Enterprise Data Protection and Dalila's data-minimization design are
  **complementary**: Dalila minimizes what reaches the model and keeps SharePoint as the
  authorization source of truth; it does not depend on, or replace, Microsoft's own enterprise
  data handling commitments.

Full design, known limitations, and assumptions (including a documented timing side-channel and
the exact permission-check logic) are in [docs/SECURITY.md](docs/SECURITY.md).

## 4. Technical Capabilities

| Capability | Purpose | Implementation status | Lab validation status |
|---|---|---|---|
| MCP tool surface (`sp_retrieve`, `sp_reveal_original`, `sp_download`, `sp_list_files`, `sp_diag`) | Expose SharePoint knowledge to Copilot Studio as callable actions | Implemented | Lab-validated against a live Copilot Studio agent (per `docs/MODEL.md`) |
| Entra ID authentication (JWT bearer, delegated user tokens only) | Identify the calling user; reject app-only tokens | Implemented; unit-tested (`TokenValidationRulesTests.cs`) | Lab-validated |
| Hybrid retrieval (SharePoint KQL + Qdrant vector search) | Combine lexical and semantic search | Implemented; unit-tested (`RetrievalDiversityTests.cs`, `DebugRetrieveEndpointTests.cs`) | Lab-validated (English/Arabic queries, per `docs/MODEL.md`) |
| Per-user SharePoint permission filtering on retrieval | Prevent returning content the caller cannot see in SharePoint | Implemented; unit-tested (`RetrievalAuthorizationTests.cs`, `PermissionGateFixtureTests.cs`, `BasePermissionsParserTests.cs`) | Lab-validated |
| Per-user SharePoint permission check on download (`sp_download`) | Prevent downloading content the caller cannot see in SharePoint | Implemented; unit-tested (`SharePointDownloadAuthorizationTests.cs`) | Not separately lab-validated end-to-end |
| Identity-bound, single-use secure reveal links | Let an authorized user view a redacted document's original without broadening general access | Implemented; unit-tested (`SecureViewAuthorizationPolicyTests.cs`, `SecureLinkServiceTests.cs`) | Lab-validated with two Entra-Connect-synced users (owner-bound, single-use, cross-user 403, per `docs/MODEL.md`) |
| Multilingual embeddings (mBERT, 768-dim, cased) | Support English and Arabic queries against the same index | Implemented; unit-tested (`BertTokenizationTests.cs`) | Lab-validated 2026-12-06: English→English, Arabic→English, Arabic→Arabic, typo-tolerant Arabic (`docs/MODEL.md`) |
| Full crawl with `.docx`/`.pdf`/`.xlsx`/`.pptx` extraction | Build the searchable index from SharePoint content | Implemented; unit-tested (`FileTextExtractorTests.cs`, `SharePointDocumentEnumerationTests.cs`) | Lab-validated: 24 files found, 22 indexed, 87 points (`docs/INCREMENTAL_CRAWL_DESIGN.md` §11) |
| Incremental crawl via `GetListItemChangesSinceToken` + checkpoint | Avoid re-crawling the whole library every cycle | Implemented behind `SP:IncrementalCrawlEnabled` (default off); unit-tested (`CheckpointStoreTests.cs`, `IndexerIncrementalFilterTests.cs`, `IndexerChangeClassificationTests.cs`, `GetListItemChangesSinceTokenRequestTests.cs`, `SharePointChangeXmlParserTests.cs`) | Lab-validated: add/modify/shrink/delete/rename cycles, each with exact point-count deltas (`docs/INCREMENTAL_CRAWL_DESIGN.md` §11) |
| Secure-site crawl exclusion (root-level + per-document) | Prevent the configured crawler from indexing documents under the secured-site path | Implemented; unit-tested (`IndexerOverlapGuardTests.cs`) | Lab-validated |
| Deterministic Qdrant point IDs; stale/excess-chunk pruning | Avoid duplicate or orphaned vectors across re-crawls | Implemented; unit-tested (`IndexerPointIdTests.cs`, `IndexerStalePointFilterTests.cs`) | Lab-validated |

"Lab-validated" means the behavior was exercised against a real SharePoint Server, Qdrant, and (for
the MCP tool surface) Copilot Studio in the lab described in
[docs/LAB_VALIDATION.md](docs/LAB_VALIDATION.md) — it is not a substitute for production testing
at scale. See [docs/LAB_VALIDATION.md](docs/LAB_VALIDATION.md) for the full lab conditions and
results, and [docs/SECURITY.md](docs/SECURITY.md) for known limitations and assumptions behind the
permission checks above.

## 5. Quick Start

Follow this sequence — each step depends on the one before it. Full details are in
[docs/DEPLOYMENT.md](docs/DEPLOYMENT.md).

1. **Review prerequisites** (below).
2. **Configure SharePoint and Qdrant** — a document library and service account to crawl, and a
   reachable Qdrant instance.
3. **Provide the mBERT ONNX model and tokenizer vocabulary** — place `model.onnx` and `vocab.txt`
   next to each project's binaries (not tracked in this repository).
4. **Configure Entra authentication and SharePoint identity mapping** — app registration plus the
   `UpnDomainToNetbios` table.
5. **Build the solution.**
6. **Run automated tests.**
7. **Run the indexer** — performs a full crawl, then loops hourly by default.
8. **Start the MCP server.**
9. **Connect Copilot Studio** to the server's `/mcp/stream` endpoint.
10. **Validate retrieval and secure access** — ask a question, confirm redacted retrieval, then
    confirm `sp_reveal_original` and the secure-view link behave as expected.

### Prerequisites

- **.NET 8 SDK** (both projects target `net8.0`).
- A **SharePoint Server (Subscription Edition), on-premises** site with a document library to
  crawl, and a service account with read access to it. (SharePoint Online/Microsoft 365 was not
  used or validated in this lab.)
- A **Qdrant** instance reachable from both processes (gRPC port, default `6334`).
- The **bert-base-multilingual-cased (mBERT) ONNX model** and its `vocab.txt`, placed next to
  each project's binaries. These files are intentionally **not** included in this repository
  (see `.gitignore`); you must supply your own export of the model. See
  [docs/MODEL.md](docs/MODEL.md) for the exact tokenizer settings (`LowerCaseBeforeTokenization =
  false`, explicit `[CLS]`/`[SEP]`) this code expects.
- An **Entra ID (Azure AD) app registration** for the MCP server, configured for delegated user
  sign-in (not app-only/client-credential flows — those are explicitly rejected).

### Configuration

Both projects ship an `appsettings.example.json` with placeholder values only — copy it to
`appsettings.json` (or an environment-specific override) and fill in your own values; real
`appsettings*.json` files are excluded from source control.

`src/SPMCP.Server/appsettings.example.json` — key sections:

- `AzureAd` — Entra ID tenant/client registration for the delegated-token `McpUser` policy.
- `SP` — `SiteUrl` (the crawled/retrieval site), `SecureSiteUrl` (the protected site used for
  `sp_reveal_original`), service-account credentials, and `UpnDomainToNetbios` (UPN domain →
  on-premises NETBIOS domain mapping used to resolve a caller's SharePoint login name).
- `Spmcp` — MCP-server-specific options (e.g. secure-link path prefix).

`src/SPMCP.Indexer/appsettings.example.json` — key sections:

- `SP` — the same site/service-account shape as above, plus `IncrementalCrawlEnabled` and
  `CheckpointPath` (see [docs/DEPLOYMENT.md](docs/DEPLOYMENT.md) for operational notes on these).
- `Qdrant` — `Host`/`Port` for the Qdrant gRPC endpoint.

Use placeholder/example values such as `https://sharepoint.example.local/sites/knowledge` and
`00000000-0000-0000-0000-000000000000` when adapting these files; do not copy real tenant IDs,
hostnames, or credentials into anything tracked by git.

```powershell
# Build
dotnet build SPMCP.sln

# Run tests
dotnet test SPMCP.sln

# Run the indexer (once, or let it run — it loops hourly by default)
dotnet run --project src/SPMCP.Indexer

# Run the server
dotnet run --project src/SPMCP.Server
```

The lab deployment runs `SPMCP.Server` under IIS and `SPMCP.Indexer` as a separate standalone
process/service — **there is no one-click deployment script in this repository today.** See
[docs/DEPLOYMENT.md](docs/DEPLOYMENT.md) for checkpoint-path, lock-file, and Qdrant-storage
operational notes that matter once you deploy outside of local development.

### Additional security considerations

- **Least-privilege identities.** The SharePoint service account used for crawling and KQL search
  only needs read access to the target library; it is never used to make an authorization
  decision on behalf of an end user.
- **Identity mapping.** A caller's Entra UPN is mapped to an on-premises SharePoint login name via
  a configured domain table (`UpnDomainToNetbios`); an unmapped domain fails closed (zero results)
  rather than silently granting access.
- **Token handling.** Only delegated user JWTs are accepted at `/mcp/stream`; app-only
  (client-credential) tokens are explicitly rejected by `TokenValidationRules`.
- **Sensitive configuration management.** Secrets live only in untracked `appsettings*.json`,
  `.env`, or certificate files, all excluded via `.gitignore`.
- **Audit logging.** Retrieval authorization decisions are logged as aggregate counts and
  sanitized failure categories only (never document titles or URLs); see
  [docs/SECURITY.md](docs/SECURITY.md) for details.
- **Known limitations.** See [docs/SECURITY.md](docs/SECURITY.md) for the full list, including a
  documented timing side-channel in retrieval and assumptions about SharePoint's effective
  permissions semantics.

## 6. Lab Validation and Limitations

**This project is a lab-validated proof of concept and is not a production-certified solution.**

Tested in the lab: full and incremental crawling (add/modify/delete/rename/shrink), hybrid
retrieval with per-user permission filtering, multilingual query handling, and the identity-bound
secure-reveal flow.

**Not validated:** moves between SharePoint libraries, change-tracking pagination beyond one page,
change-token expiry/full reconciliation, concurrent editors, and libraries larger than the lab's.

See [docs/LAB_VALIDATION.md](docs/LAB_VALIDATION.md) for the complete picture, including exact
point-count deltas for each incremental-crawl scenario.

## 7. Roadmap

Potential future work — **none of the following is implemented today**:

- Microsoft Purview sensitivity labeling and governance integration.
- Customer-controlled redaction workflows (beyond the demonstrated pattern).
- Deployment simplification (e.g. containerized or scripted install).
- Additional enterprise data sources beyond SharePoint.
- Operational hardening (monitoring, alerting, scaled-out crawling, pagination support for
  change-tracking responses).

## 8. Articles and Resources

- Dalila LinkedIn article: ["Bringing Modern AI to On-Premises SharePoint: The Story Behind Dalila
  (دليلة)"](https://www.linkedin.com/pulse/bringing-modern-ai-on-premises-sharepoint-story-behind-ahmed-elshawa-rol1e/)
- Demonstration video: see [See Dalila in Action](#see-dalila-in-action) above.
- Future technical articles: *to be added as they are published.*

## 9. Documentation Index

- [docs/ARCHITECTURE.md](docs/ARCHITECTURE.md) — detailed, code-referenced architecture.
- [docs/SECURITY.md](docs/SECURITY.md) — full security review and known limitations.
- [docs/DEPLOYMENT.md](docs/DEPLOYMENT.md) — operational/deployment notes, including checkpoint
  path, lock file, and Qdrant storage guidance.
- [docs/INCREMENTAL_CRAWLING.md](docs/INCREMENTAL_CRAWLING.md) — incremental crawl design and
  behavior.
- [docs/LAB_VALIDATION.md](docs/LAB_VALIDATION.md) — full lab validation results and conditions.
- [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md) — common problems and how to diagnose them.
- [docs/MODEL.md](docs/MODEL.md) — embedding model selection and tokenizer configuration.
- [docs/INCREMENTAL_CRAWL_DESIGN.md](docs/INCREMENTAL_CRAWL_DESIGN.md) — full incremental-crawl
  design and implementation history.
