# Security

This document summarizes the authentication, authorization, and data-handling design, and lists
the known limitations identified during review. It is derived from source inspection and from
two internal review packs (`DOWNLOAD_SECURITY_REVIEW.md` and `RETRIEVAL_SECURITY_REVIEW.md`,
deliberately **not** tracked in this repository — see [Excluded review documents](#excluded-review-documents)
below) cross-checked against the current state of `main`.

## Authentication

- `SPMCP.Server` uses `Microsoft.Identity.Web` with two separate schemes:
  - A `JwtBearer` scheme guarding `/mcp/stream` behind the `McpUser` authorization policy.
  - A cookie/OIDC scheme for the interactive `/secure-view/{id}` sign-in flow.
- `TokenValidationRules.IsAcceptable` enforces three conditions on every bearer token before it is
  treated as a valid caller identity: the token must carry an `oid` claim, must **not** have
  `idtyp == "app"` (i.e. app-only/client-credential tokens are explicitly rejected), and must
  include the `access_as_user` scope. This is unit-tested in `TokenValidationRulesTests.cs`.

## Authorization

### Retrieval (`sp_retrieve`, `sp_list_files`, `/debug/retrieve`)

These are the only three call sites of `RetrievalService.RetrieveAsync`. All three pass a
server-resolved `CallerContext?` into `RetrieveAsync`, which filters **both** the Qdrant and the
SharePoint KQL candidate sets through `FilterAuthorizedAsync` — calling `UserCanReadAsync` against
the caller's real SharePoint effective permissions — before any document content is downloaded,
scored, or returned. A `null` caller (unauthenticated, or UPN-to-login mapping failure) yields
zero results. Documents whose identity cannot be resolved, or whose authorization decision was
never recorded, are excluded by default — there is no implicit-allow path. This is unit-tested in
`RetrievalAuthorizationTests.cs` and `PermissionGateFixtureTests.cs`.

### Download (`sp_download`)

`DownloadAsync` resolves the requested path through `DocumentIdentityResolver` and
`SharePointLocationGuard` (rejecting malformed paths, traversal attempts, unexpected hosts, and
paths inside the secured site), then calls `UserCanReadAsync` for the authenticated caller before
downloading content. This is unit-tested in `SharePointDownloadAuthorizationTests.cs`.

> An earlier internal review pack (`RETRIEVAL_SECURITY_REVIEW.md`, §4.2) flagged `sp_download` as
> performing **no** permission check at all. That finding predates a subsequent fix
> ("enforce per-user authorization on document downloads") that added the
> `UserCanReadAsync`/`SharePointLocationGuard` checks described above and is reflected in the
> current code and tests. The review pack itself is kept untracked rather than updated in place;
> treat the current source and tests, not that pack, as authoritative.

### Secure reveal (`sp_reveal_original`)

Resolves the caller's UPN to a SharePoint login, checks `UserCanReadAsync` against the **secure**
site before downloading anything, stores the extracted text via `SecureLinkService.StoreData`
bound to the caller's `oid`, and returns a `{securePathPrefix}/{id}` link.
`/secure-view/{id}` calls `TryAuthorizeAndConsume`, which requires the current session's `oid` to
match the link's owner and removes the stored entry on first successful access — confirmed
owner-bound and single-use by direct source inspection, not merely by design intent. Unit-tested
in `SecureViewAuthorizationPolicyTests.cs` and `SecureLinkServiceTests.cs`.

## Logging

Retrieval authorization decisions are logged (`[RETRIEVE AUTHZ]`) as aggregate counts and
sanitized failure categories only (`distinctDocs`, `checks`, `authorized`, `excluded`,
`passagesEligible`, `durationMs`, `failureCategories`) — never document titles or URLs. The
pre-existing `[HYBRID SEARCH]` / `[RETRIEVE]` log lines likewise log only aggregate counts and the
first 40 characters of the query text.

## Known limitations and assumptions

These are carried forward from the internal review packs and have been cross-checked against the
current codebase; none of them are fixed by this documentation change.

- **Permission-bit assumption.** `ViewListItems` (`BasePermissions` bit 0) is treated as
  sufficient evidence of "can read content." Standard SharePoint permission levels that grant
  `ViewListItems` also grant read access to file content, but this does not independently verify
  every possible custom permission level.
- **Site-identity assumption.** The retrieval permission check assumes `SP:SiteUrl` always refers
  to the exact same library the indexer actually crawled; there is no independent verification
  that the two have not drifted apart.
- **Real-time permission check, no local caching.** Every retrieval/download/reveal request makes
  a fresh `GetUserEffectivePermissions` call — there is no permission caching in this code, so the
  main residual risk is SharePoint-side propagation lag between an AD/Entra group change and
  SharePoint's own permission cache, not staleness introduced by this code.
- **UPN-to-login mapping completeness.** `ConfigLoginNameMapper.MapUpnToLogin` depends on
  `SP:UpnDomainToNetbios` covering every domain of every caller who should have access. An
  unmapped domain fails closed (zero results) — safe, but could also deny a legitimate user;
  validate this mapping for every configured domain in your environment.
- **Trust in the service account's own SharePoint REST response.** The service account (not the
  caller) makes the actual `GetUserEffectivePermissions(@u)` call on the caller's behalf. This
  assumes SharePoint does not silently scope that result to what the *service account* can see,
  which would only produce false negatives (safe), not false positives.
- **KQL results are treated as untrimmed.** The implementation does not assume the SharePoint KQL
  branch is already security-trimmed for the caller, and applies the same permission gate to it
  as to Qdrant candidates.
- **Timing side channel (low severity).** `FilterAuthorizedAsync` only performs a real permission
  check for documents that actually appear as retrieval candidates, so "zero candidates matched"
  and "candidates matched but all excluded" can differ in response latency, even though both
  return the same empty-result message. This could, in principle, let a caller infer a document's
  *existence* (not its content, title, or URL) through repeated timing probes. This is a generic
  retrieval timing side-channel, not a functional authorization bypass.
- **Redaction is a pattern, not an engine.** As stated in the root README, there is no
  automated content-classification or redaction engine in this repository; the "redacted content
  retrieval" capability reflects what reaches the model through the indexed/chunked text path for
  documents prepared with that pattern in mind, not a general-purpose scanner.

## Secrets and configuration hygiene

- Real `appsettings.json` files for both projects, `appsettings.Development.json`,
  `appsettings.Production.json`, `appsettings.*.local.json`, `*.pfx`, `*.cer`, `*.key`, and `.env`
  are all excluded via `.gitignore`. Only `appsettings.example.json` (placeholder values) is
  tracked for each project.
- The embedding model (`model.onnx`), its vocabulary (`vocab.txt`), and onnxruntime native
  binaries are excluded from the repository and must be supplied separately; see
  [MODEL.md](MODEL.md).

## Excluded review documents

`docs/DOWNLOAD_SECURITY_REVIEW.md` and `docs/RETRIEVAL_SECURITY_REVIEW.md` are internal,
line-reference-heavy review artifacts kept locally but intentionally **not** committed to this
repository. This document (`SECURITY.md`) summarizes their durable findings for the public
repository without reproducing full code excerpts.
