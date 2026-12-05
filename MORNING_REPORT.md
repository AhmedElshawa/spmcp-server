# Overnight task — morning report

Branch: `feature/per-user-auth`
Started from commit: `6176f04` ("docs: validation results 2026-12-05")

## Stage 0 — baseline

- `dotnet restore SPMCP.sln`: succeeded (slow NuGet resolution, ~8 min; no network/SharePoint/Qdrant access performed — restore only talks to the configured NuGet feed, which is required tooling infrastructure, not an application network call).
- `dotnet build SPMCP.sln -c Release`: **Build OK**, 0 errors, 16 pre-existing warnings (nullable-reference and NU1902 advisory on `Microsoft.Identity.Web` 3.3.0 — pre-existing, not introduced by this task).
- Confirmed `Microsoft.Identity.Web` 3.3.0 is already referenced by `src/SPMCP.Server/SPMCP.csproj` — no new package reference needed for Stage 1.
- Confirmed the build does not require `model.onnx` / `vocab.txt` (they are `.gitignore`d and not present in this checkout); build succeeded without them.

**Baseline: build OK**

## Stage 1 — user-token authentication

Status: **done**. Commit `549cfb0`.

Files changed:
- `src/SPMCP.Server/Program.cs` — added `Microsoft.AspNetCore.Authentication.JwtBearer` using; registered a second auth scheme (`AddMicrosoftIdentityWebApi`, scheme name `JwtBearerDefaults.AuthenticationScheme` = "Bearer") on the same `AuthenticationBuilder` as the existing cookie/OIDC `AddMicrosoftIdentityWebApp` scheme, without changing the default scheme. Added an `OnTokenValidated` handler that fails (logs Warning) when `oid` is missing, `idtyp == "app"`, or `scp` is missing/doesn't contain `access_as_user`. Added authorization policy `"McpUser"` (JwtBearer scheme, authenticated, `RequireClaim("oid")`). Changed `app.MapMcp("/mcp/stream").AllowAnonymous()` to `.RequireAuthorization("McpUser")`.
- `src/SPMCP.Server/appsettings.example.json` — added an `"_Comment"` key under `AzureAd` noting the API must expose a delegated scope `access_as_user` (JSON has no native comment syntax; chose a `_Comment` key as the smallest convention-compatible way to document this inline).

Notes/ambiguous-decision log:
- `Microsoft.AspNetCore.Authentication.JwtBearer` and `Microsoft.Identity.Web` 3.3.0 were already referenced in `SPMCP.csproj` — no package changes were needed.
- `AddMicrosoftIdentityWebApp(...)` returns a derived builder type that is not statically an `AuthenticationBuilder`, so `AddMicrosoftIdentityWebApi` could not be chained directly off its return value (compiler error). Fixed by calling both extension methods off the original `AuthenticationBuilder` instance returned by `AddAuthentication(...)` instead of chaining — functionally identical registration, same `IServiceCollection`.

## Stage 2 — caller context

Status: **done**. Commit `ca92742`.

Files changed:
- `src/SPMCP.Server/Program.cs` — added `builder.Services.AddHttpContextAccessor()`; added `CallerContext` record (`Oid`, `Upn`, `Name`), `ICallerContextProvider` interface (`GetRequired()`), and a scoped `CallerContextProvider` implementation reading `oid`/`preferred_username` (fallback `upn`)/`name` from `HttpContext.User`, throwing `UnauthorizedAccessException` if `oid` is missing or `HttpContext` is null; registered via `AddScoped<ICallerContextProvider, CallerContextProvider>()`. Injected `ICallerContextProvider` into `SharePointTools`'s constructor (new `_caller` field, not yet used by any method body — wiring only, per Stage 2 scope).

## Stage 3 — owner-bound single-use links

Status: **done**. Commit (pending).

Files changed:
- `src/SPMCP.Server/Program.cs`:
  - `SecureLinkService.StoreData` changed to `StoreData(string data, string ownerOid, string sourceUrl)`, storing a private `SecureLinkEntry` record `{ Data, OwnerOid, SourceUrl, CreatedUtc }` under key `SECURE_{id}`; 5-minute absolute expiry unchanged.
  - Added `SecureLinkService.TryRetrieve(string id, string requesterOid, out string data)`: returns `false` without side effects if the id is missing/expired or `OwnerOid != requesterOid`; on success removes the cache entry (single-use) and returns `true`.
  - `RevealOriginalAsync`: now resolves the caller via `ICallerContextProvider.GetRequired()`, passes `caller.Oid` and `secureFullUrl` to `StoreData`, and logs `Information` `"[REVEAL] oid={Oid} upn={Upn} file={Url} linkId={Id}"` via structured logging (message-template form, not string interpolation). Return shape (`{ ok, message, secure_link }` / `{ ok, error }`) is unchanged.
  - Deleted `UnmaskAsync` (the `sp_unmask` MCP tool) and `DataMaskingService` entirely — class definition, DI registration (`AddSingleton<DataMaskingService>()`), and the `_masker` constructor parameter/field on `SharePointTools`.
  - `/secure-view/{id}` endpoint: still `.RequireAuthorization()` on the default (cookie/OIDC) scheme; now reads the signed-in `oid` claim from `HttpContext.User`, calls `TryRetrieve(id, oid, out data)`, and returns `Results.Content("Not authorised for this link", "text/plain", statusCode: 403)` on failure (logging a Warning), or renders the page as before and logs `Information` `"[VIEW] oid={Oid} linkId={Id}"` on success.
  - Deleted the commented-out duplicate `/secure-view/{id}` endpoint (dead code block, ~45 lines) that sat between the live endpoint and the `/mcp/stream` mapping.

Notes/ambiguous-decision log:
- Also deleted a second, unrelated piece of dead code: a fully commented-out earlier draft of `RevealOriginalAsync` (the `//[McpServerTool...]` block immediately above the live method). It was directly adjacent to the method this stage modifies and already non-functional (commented out); removing it avoided leaving stale code referencing the just-deleted `StoreData(string)` overload in a comment. Logged here per the "no refactors outside listed stages" rule, since it was not explicitly named by line number in the Stage 3 instructions.
- The instructions said "return `Results.StatusCode(403)` with body ...". `Results.StatusCode(int)` in ASP.NET Core minimal APIs does not accept a body parameter, so the smallest change that satisfies "403 status + exact body text" was `Results.Content(text, "text/plain", statusCode: 403)`.
- `DataMaskingService`'s `Mask`/`Unmask` were literal no-op passthroughs (confirmed in the earlier read-only audit) and are not called anywhere else in the codebase (`sp_retrieve`/`sp_download`/`sp_list_files`/`sp_diag` never called `Mask`), so removing them has no behavioral effect beyond removing the (already-fake) `sp_unmask` tool.
