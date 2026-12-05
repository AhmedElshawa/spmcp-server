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

Status: **done**. Commit `9afc3e8`.

Files changed:
- `src/SPMCP.Server/Program.cs` — added `builder.Services.AddHttpContextAccessor()`; added `CallerContext` record (`Oid`, `Upn`, `Name`), `ICallerContextProvider` interface (`GetRequired()`), and a scoped `CallerContextProvider` implementation reading `oid`/`preferred_username` (fallback `upn`)/`name` from `HttpContext.User`, throwing `UnauthorizedAccessException` if `oid` is missing or `HttpContext` is null; registered via `AddScoped<ICallerContextProvider, CallerContextProvider>()`. Injected `ICallerContextProvider` into `SharePointTools`'s constructor (new `_caller` field, not yet used by any method body — wiring only, per Stage 2 scope).
