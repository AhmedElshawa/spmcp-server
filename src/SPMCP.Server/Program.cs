// ------------------------------------------------------------
// MCP SERVER - "PLATINUM SHADOW EDITION" (FINAL VERIFIED)
// Date: 2025-12-01
// ------------------------------------------------------------

#nullable enable
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.AspNetCore.Authentication;
using Microsoft.AspNetCore.Authentication.Cookies;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using Microsoft.AspNetCore.Mvc;
using Microsoft.Extensions.Caching.Memory;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Microsoft.Identity.Web;
using Microsoft.ML;
using Microsoft.ML.Data;
using Microsoft.ML.Tokenizers;
using ModelContextProtocol.AspNetCore;
using ModelContextProtocol.Server;
using System.Collections.Concurrent;
using System.ComponentModel;
using System.ComponentModel.DataAnnotations;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

// ------------------------------------------------------------
// 1. HOST SETUP
// ------------------------------------------------------------
var builder = WebApplication.CreateBuilder(args);

// Logging
builder.Logging.ClearProviders();
builder.Logging.AddConsole();

builder.Services.AddMemoryCache();
builder.Services.AddHttpContextAccessor();

// Auth (Entra ID)
// Browser/cookie scheme (unchanged): used for the /secure-view interactive sign-in flow.
var authBuilder = builder.Services.AddAuthentication(OpenIdConnectDefaults.AuthenticationScheme);
authBuilder.AddMicrosoftIdentityWebApp(builder.Configuration.GetSection("AzureAd"));

// Keep the OIDC-issued cookie principal's "oid" under the short v2.0 claim name (not remapped to
// the long objectidentifier URI), matching the StoreData/TryRetrieve OwnerOid comparison below.
// ClaimNames.FindOid still falls back to the long URI, so either form is tolerated regardless.
builder.Services.Configure<OpenIdConnectOptions>(OpenIdConnectDefaults.AuthenticationScheme, o =>
{
    o.MapInboundClaims = false;
});

// API/token scheme (new): used by the MCP endpoint to authenticate the calling user via a
// delegated access token instead of AllowAnonymous(). Registered alongside the cookie scheme
// above without changing the default scheme, so the browser flow is unaffected.
authBuilder.AddMicrosoftIdentityWebApi(
    configureJwtBearerOptions: options =>
    {
        // v1.0 Entra tokens emit long-form claim URIs instead of the short v2.0 names (oid, upn, scp);
        // disable the inbound claim-type remapping so both forms are available to ClaimNames below,
        // and point Name/Role at the claim types this app actually uses.
        options.MapInboundClaims = false;
        options.TokenValidationParameters.NameClaimType = "preferred_username";
        options.TokenValidationParameters.RoleClaimType = "roles";

        options.Events ??= new JwtBearerEvents();
        var existingOnTokenValidated = options.Events.OnTokenValidated;
        options.Events.OnTokenValidated = async context =>
        {
            if (existingOnTokenValidated is not null)
            {
                await existingOnTokenValidated(context);
            }

            var logger = context.HttpContext.RequestServices
                .GetRequiredService<ILoggerFactory>()
                .CreateLogger("Auth");

            if (!TokenValidationRules.IsAcceptable(context.Principal, out var failureReason))
            {
                logger.LogWarning("JWT rejected: {Reason}", failureReason);
                context.Fail(failureReason);
                return;
            }
        };
    },
    configureMicrosoftIdentityOptions: builder.Configuration.GetSection("AzureAd").Bind,
    jwtBearerScheme: JwtBearerDefaults.AuthenticationScheme);

builder.Services.AddAuthorization(options =>
{
    // Remove global fallback to allow the Bot to access /mcp/stream anonymously
    // options.FallbackPolicy = options.DefaultPolicy; 

    // Required by MCP endpoints: delegated user token only (JwtBearer scheme), with an 'oid' claim.
    options.AddPolicy("McpUser", policy =>
        policy.AddAuthenticationSchemes(JwtBearerDefaults.AuthenticationScheme)
              .RequireAuthenticatedUser()
              .RequireClaim("oid"));

    SecureViewAuthorizationPolicy.Apply(options);
});

// Config: "Spmcp" section — validated at startup; a missing/invalid key throws immediately with a
// clear message instead of silently falling back to a hardcoded value (see SpmcpServerOptions above).
builder.Services.AddOptions<SpmcpServerOptions>()
    .Bind(builder.Configuration.GetSection("Spmcp"))
    .ValidateDataAnnotations()
    .ValidateOnStart();

// Services
builder.Services.AddSingleton<SecureLinkService>();
builder.Services.AddSingleton<RetrievalService>();
builder.Services.AddSingleton<SharePointService>();
builder.Services.AddScoped<ICallerContextProvider, CallerContextProvider>();
builder.Services.AddSingleton<ILoginNameMapper, ConfigLoginNameMapper>();
builder.Services.AddSingleton<SynonymService>(sp =>
    new SynonymService("synonyms.json", sp.GetRequiredService<ILogger<SynonymService>>()));

// AI Brain (Thread-Safe)
builder.Services.AddSingleton<BertEngine>(sp =>
{
    var modelPath = Path.Combine(AppContext.BaseDirectory, "model.onnx");
    var vocabPath = Path.Combine(AppContext.BaseDirectory, "vocab.txt");
    if (!File.Exists(modelPath) || !File.Exists(vocabPath))
    {
        Console.WriteLine("⚠️ AI Model missing. Semantic Reranking DISABLED.");
        return null!;
    }
    var embeddingDimension = sp.GetRequiredService<IOptions<SpmcpServerOptions>>().Value.EmbeddingDimension;
    return new BertEngine(modelPath, vocabPath, embeddingDimension);
});

builder.Services.AddSingleton<Qdrant.Client.QdrantClient>(sp =>
{
    var spmcp = sp.GetRequiredService<IOptions<SpmcpServerOptions>>().Value;
    return new Qdrant.Client.QdrantClient(host: spmcp.QdrantHost, port: spmcp.QdrantPort);
});
// Config
builder.Services.AddOptions<SharePointOptions>().Configure<IOptions<SpmcpServerOptions>>((cfg, spmcpOpt) =>
{
    var c = builder.Configuration;
    var spmcp = spmcpOpt.Value;
    cfg.SiteUrl = c["SP:SiteUrl"] ?? spmcp.MaskedSiteUrl;
    cfg.SecureSiteUrl = c["SP:SecureSiteUrl"] ?? spmcp.SecureSiteUrl;
    cfg.PublicUrl = c["SP:PublicUrl"] ?? spmcp.PublicUrl;
    cfg.Domain = c["SP:Domain"];
    cfg.Username = c["SP:Username"];
    cfg.Password = c["SP:Password"];
});

// HTTP Client
builder.Services.AddHttpClient<SharePointClient>((sp, http) =>
{
    var opt = sp.GetRequiredService<IOptions<SharePointOptions>>().Value;
    http.BaseAddress = new Uri(opt.SiteUrl.TrimEnd('/') + "/");
    http.DefaultRequestHeaders.TryAddWithoutValidation("Accept", "application/json;odata=verbose");
    http.Timeout = TimeSpan.FromSeconds(60);
})
.ConfigurePrimaryHttpMessageHandler(sp =>
{
    var opt = sp.GetRequiredService<IOptions<SharePointOptions>>().Value;
    return new SocketsHttpHandler
    {
        Credentials = new NetworkCredential(opt.Username, opt.Password, opt.Domain),
        UseCookies = true,
        AllowAutoRedirect = true
    };
});

builder.Services.AddMcpServer()
    .WithHttpTransport()
    .WithToolsFromAssembly(typeof(Program).Assembly);

var app = builder.Build();

var securePathPrefix = app.Services.GetRequiredService<IOptions<SpmcpServerOptions>>().Value.SecurePathPrefix.Trim('/');

// ------------------------------------------------------------
// 2. ENDPOINTS
// ------------------------------------------------------------
app.UseHttpsRedirection();
app.UseRouting();
app.UseAuthentication();
app.UseAuthorization();

app.MapGet($"/{securePathPrefix}/{{id}}", (string id, HttpContext http, SecureLinkService secureService, ILoggerFactory loggerFactory) =>
{
    var logger = loggerFactory.CreateLogger("SecureView");
    // Authorization ("SecureViewUser" policy) already guarantees an authenticated principal here;
    // this only decides whether that principal is the link's owner. ClaimNames.FindOid tolerates
    // both the short "oid" name and the long objectidentifier URI.
    var oid = ClaimNames.FindOid(http.User);
    if (!SecureViewAccess.TryAuthorizeAndConsume(secureService, oid, id, out var data))
    {
        logger.LogWarning("[VIEW] denied linkId={Id} oid={Oid}", id, oid ?? "(none)");
        return Results.Content("Not authorised for this link", "text/plain", statusCode: StatusCodes.Status403Forbidden);
    }
    logger.LogInformation("[VIEW] oid={Oid} linkId={Id}", oid, id);

    // AUTO-HIGHLIGHTER LOGIC:
    // Wraps likely "Values" (Amounts, IBANs, IDs) in a green span
    string formattedData = WebUtility.HtmlEncode(data);

    // Highlight Currency (e.g., $10,000, 500 USD)
    formattedData = Regex.Replace(formattedData, @"(\$|€|£|USD|EUR|GBP)\s?([0-9,]+(\.[0-9]{2})?)", "<span class='val'>$1$2</span>");

    // Highlight IBAN-like/Account patterns (Long alphanumeric strings)
    formattedData = Regex.Replace(formattedData, @"\b([A-Z]{2}[0-9]{2}[A-Z0-9]{10,30})\b", "<span class='val'>$1</span>");

    // Highlight Labels (Words ending in colon) to mimic the bot's list format
    formattedData = Regex.Replace(formattedData, @"^([A-Z][a-zA-Z0-9\s]+):", "<span class='label'>$1:</span>", RegexOptions.Multiline);

    var html = $@"
        <!DOCTYPE html>
        <html lang='en'>
            <head>
                <meta charset='utf-8'> 
                <title>Secure View</title>
                <style>
                    body {{ font-family: 'Segoe UI', sans-serif; padding: 40px; background-color: #f3f4f6; display:flex; justify-content:center; }}
                    .card {{ background: white; padding: 40px; border-radius: 8px; box-shadow: 0 4px 20px rgba(0,0,0,0.08); max-width: 750px; width:100%; }}
                    .header {{ border-bottom: 1px solid #e5e7eb; padding-bottom: 20px; margin-bottom: 20px; }}
                    .badge {{ background: #fee2e2; color: #991b1b; padding: 4px 10px; border-radius: 4px; font-size: 12px; font-weight: bold; letter-spacing: 0.5px; text-transform: uppercase; }}
                    
                    /* THE DOCUMENT LOOK */
                    .content {{ 
                        font-family: 'Consolas', 'Monaco', monospace; 
                        font-size: 15px; 
                        line-height: 1.6;
                        color: #374151;
                        white-space: pre-wrap; 
                    }}
                    
                    /* HIGHLIGHT CLASSES */
                    .val {{ background-color: #dcfce7; color: #166534; font-weight: bold; padding: 0 4px; border-radius: 3px; }} /* Green for Values */
                    .label {{ color: #111; font-weight: 700; text-decoration: underline; text-decoration-color: #cbd5e1; }}
                    
                </style>
            </head>
            <body>
                <div class='card'>
                    <div class='header'>
                        <span class='badge'>🔒 Restricted Access</span>
                        <h2 style='margin: 10px 0 0 0; color: #111;'>Secure Document Viewer</h2>
                    </div>
                    
                    <div class='content'>{formattedData}</div>

                    <p style='text-align: center; color: #9ca3af; margin-top: 40px; font-size: 12px; border-top: 1px solid #e5e7eb; padding-top: 20px;'>
                        ACCESS ID: {WebUtility.HtmlEncode(id)} &bull; AUDIT LOGGED
                    </p>
                </div>
            </body>
        </html>";

    return Results.Content(html, "text/html; charset=utf-8");

}).RequireAuthorization(SecureViewAuthorizationPolicy.Name);

// MCP endpoint: now requires a validated delegated user token (see "McpUser" policy above).
app.MapMcp("/mcp/stream").RequireAuthorization("McpUser");
app.MapGet("/healthz", () => Results.Ok(new { status = "ok" })).AllowAnonymous();
DebugRetrieveEndpoint.Map(app);

app.Run();

// ------------------------------------------------------------
// 3. SERVICES
// ------------------------------------------------------------

// Extracted from the AddAuthorization lambda so the policy's schemes/requirements can be
// asserted directly in a unit test without hosting the app.
public static class SecureViewAuthorizationPolicy
{
    public const string Name = "SecureViewUser";

    public static void Apply(Microsoft.AspNetCore.Authorization.AuthorizationOptions options)
    {
        // Required by /secure-view: browser sign-in only (Cookie + OpenIdConnect schemes). Listing
        // both schemes explicitly makes the authorization middleware issue a Challenge on each when
        // the request is unauthenticated, so the OpenIdConnect handler's 302 redirect to Entra
        // sign-in wins instead of the Cookie handler's bare 401/403.
        options.AddPolicy(Name, policy =>
            policy.AddAuthenticationSchemes(CookieAuthenticationDefaults.AuthenticationScheme, OpenIdConnectDefaults.AuthenticationScheme)
                  .RequireAuthenticatedUser());
    }
}

// Tolerates both the short v2.0 Entra claim names and the long-form v1.0 claim URIs, since
// options.MapInboundClaims = false (Stage 1 auth setup) means no automatic remapping occurs.
public static class ClaimNames
{
    private const string OidLongUri = "http://schemas.microsoft.com/identity/claims/objectidentifier";
    private const string UpnLongUri = "http://schemas.xmlsoap.org/ws/2005/05/identity/claims/upn";
    private const string ScopeLongUri = "http://schemas.microsoft.com/identity/claims/scope";

    public static string? FindOid(System.Security.Claims.ClaimsPrincipal? principal) =>
        principal?.FindFirst("oid")?.Value ?? principal?.FindFirst(OidLongUri)?.Value;

    public static string? FindUpn(System.Security.Claims.ClaimsPrincipal? principal) =>
        principal?.FindFirst("upn")?.Value ?? principal?.FindFirst(UpnLongUri)?.Value;

    public static string? FindScp(System.Security.Claims.ClaimsPrincipal? principal) =>
        principal?.FindFirst("scp")?.Value ?? principal?.FindFirst(ScopeLongUri)?.Value;
}

// Pure predicate extracted from OnTokenValidated so it can be unit-tested without a real JwtBearer pipeline.
public static class TokenValidationRules
{
    public static bool IsAcceptable(System.Security.Claims.ClaimsPrincipal? principal, out string failureReason)
    {
        var oid = ClaimNames.FindOid(principal);
        var idtyp = principal?.FindFirst("idtyp")?.Value;
        var scp = ClaimNames.FindScp(principal);

        if (string.IsNullOrEmpty(oid))
        {
            failureReason = "Token missing required 'oid' claim.";
            return false;
        }
        if (string.Equals(idtyp, "app", StringComparison.OrdinalIgnoreCase))
        {
            failureReason = "App-only tokens are not permitted; a delegated user token is required.";
            return false;
        }
        if (string.IsNullOrEmpty(scp) || !scp.Split(' ').Contains("access_as_user"))
        {
            failureReason = "Token missing required 'access_as_user' delegated scope.";
            return false;
        }
        failureReason = "";
        return true;
    }
}

// Caller identity extracted from the validated delegated user token (see Stage 1 "McpUser" policy).
public sealed record CallerContext(string Oid, string? Upn, string? Name);

public interface ICallerContextProvider
{
    CallerContext GetRequired();
}

public sealed class CallerContextProvider : ICallerContextProvider
{
    private readonly IHttpContextAccessor _httpContextAccessor;
    public CallerContextProvider(IHttpContextAccessor httpContextAccessor) => _httpContextAccessor = httpContextAccessor;

    public CallerContext GetRequired()
    {
        var httpContext = _httpContextAccessor.HttpContext
            ?? throw new UnauthorizedAccessException("No HttpContext is available to resolve the caller identity.");
        var user = httpContext.User;
        var oid = ClaimNames.FindOid(user);
        if (string.IsNullOrEmpty(oid))
        {
            throw new UnauthorizedAccessException("Caller identity is missing the required 'oid' claim.");
        }
        var upn = user?.FindFirst("preferred_username")?.Value ?? ClaimNames.FindUpn(user);
        var name = user?.FindFirst("name")?.Value;
        return new CallerContext(oid, upn, name);
    }
}

// Mirrors the /secure-view/{id} guard as a standalone, testable predicate: only retrieves (and
// consumes) the single-use entry when the caller carries an oid claim; never calls TryRetrieve
// (so the entry is never removed) when the principal has no oid.
public static class SecureViewAccess
{
    public static bool TryAuthorizeAndConsume(SecureLinkService secureService, string? oid, string id, out string data)
    {
        data = string.Empty;
        return !string.IsNullOrEmpty(oid) && secureService.TryRetrieve(id, oid, out data);
    }
}

public class SecureLinkService
{
    private readonly IMemoryCache _cache;
    public SecureLinkService(IMemoryCache cache) => _cache = cache;

    private sealed record SecureLinkEntry(string Data, string OwnerOid, string SourceUrl, DateTime CreatedUtc);

    public string StoreData(string data, string ownerOid, string sourceUrl)
    {
        var id = Guid.NewGuid().ToString();
        var entry = new SecureLinkEntry(data, ownerOid, sourceUrl, DateTime.UtcNow);
        _cache.Set($"SECURE_{id}", entry, TimeSpan.FromMinutes(5));
        return id;
    }

    // Single-use: returns false (and does not remove anything) if the link is missing/expired or
    // the requester is not the owner that created it. On success, removes the entry so it cannot
    // be retrieved again.
    public bool TryRetrieve(string id, string requesterOid, out string data)
    {
        data = string.Empty;
        var key = $"SECURE_{id}";
        if (!_cache.TryGetValue(key, out SecureLinkEntry? entry) || entry is null)
        {
            return false;
        }
        if (!string.Equals(entry.OwnerOid, requesterOid, StringComparison.Ordinal))
        {
            return false;
        }
        data = entry.Data;
        _cache.Remove(key);
        return true;
    }
}

public class SynonymService
{
    public Dictionary<string, string[]> Map { get; } = new();
    public SynonymService(string path, ILogger log)
    {
        try { if (File.Exists(path)) Map = JsonSerializer.Deserialize<Dictionary<string, string[]>>(File.ReadAllText(path)) ?? new(); }
        catch (Exception ex) { log.LogError(ex, "Synonym load failed"); }
    }
}

// ------------------------------------------------------------
// 4. RETRIEVAL SERVICE (The Brain)
// ------------------------------------------------------------
// Debug/smoke-test endpoint backing tools/retrieval-smoke.ps1: returns per-file best score and
// passage count for a query so diversity can be eyeballed without a full MCP client round-trip.
// Guarded by the same policy as the MCP endpoint, since it can trigger downloads of arbitrary
// document content for anyone holding a valid McpUser token. A separate static class (rather than
// an inline lambda in Program.cs) so its authorization metadata can be asserted in a unit test
// without hosting the full app / Azure AD configuration.
public static class DebugRetrieveEndpoint
{
    public const string RequiredPolicy = "McpUser";

    public static void Map(IEndpointRouteBuilder app)
    {
        app.MapGet("/debug/retrieve", async (string q, int top, [FromServices] RetrievalService retrieval, [FromServices] ICallerContextProvider callerProvider, CancellationToken ct) =>
        {
            // Caller identity is resolved server-side from the authenticated request (never from
            // a query parameter), and passed into the same permission-trimmed RetrieveAsync used
            // by sp_retrieve, so this debug view can never expose unauthorized candidates.
            CallerContext caller;
            try { caller = callerProvider.GetRequired(); }
            catch (UnauthorizedAccessException) { return Results.Unauthorized(); }

            var topPassages = top > 0 ? top : 10;
            var results = await retrieval.RetrieveAsync(q, "Documents", 100, topPassages, caller, ct);

            var table = results
                .GroupBy(r => r.ServerRelativeUrl)
                .Select(g => new
                {
                    file = g.Key,
                    title = g.First().Title,
                    bestScore = g.Max(p => p.Score),
                    passageCount = g.Count()
                })
                .OrderByDescending(x => x.bestScore)
                .ToList();

            return Results.Ok(table);
        }).RequireAuthorization(RequiredPolicy);
    }
}

// Resolves a candidate document's actual indexed/retrieved identity to a normalized key so
// repeated chunks and duplicate references to the same file only need one permission check.
// Never substitutes a different library's URL: it only strips the scheme/host, decodes, and
// trims query/fragment from whatever path the candidate already carries. Returns null (fail
// closed -- the caller must exclude the candidate) when the path cannot be resolved
// unambiguously, e.g. malformed input or a path-traversal segment.
public static class DocumentIdentityResolver
{
    public static string? Normalize(string? serverRelativeUrlOrAbsolute)
    {
        if (string.IsNullOrWhiteSpace(serverRelativeUrlOrAbsolute)) return null;

        // Reject any raw ".." segment before Uri parsing: Uri silently collapses/resolves "..",
        // which would otherwise let a crafted path normalize to (and have its permission checked
        // against) a different document than the one the candidate actually named.
        if (ContainsDotDotSegment(serverRelativeUrlOrAbsolute)) return null;

        string path;
        try
        {
            if (serverRelativeUrlOrAbsolute.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                serverRelativeUrlOrAbsolute.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                path = new Uri(serverRelativeUrlOrAbsolute).AbsolutePath;
            }
            else
            {
                // Server-relative input: resolve against a placeholder base purely so Uri parsing
                // strips any query string/fragment and validates the path is well-formed.
                path = new Uri(new Uri("http://local-placeholder/"), serverRelativeUrlOrAbsolute).AbsolutePath;
            }
        }
        catch
        {
            return null;
        }

        string decoded;
        try
        {
            // The indexer/KQL layer sometimes emits "~" in place of an encoded space (see
            // GetValidUrl); fold that in before decoding so both forms collapse to one key.
            decoded = Uri.UnescapeDataString(path.Replace("~", "%20"));
        }
        catch
        {
            return null;
        }

        if (string.IsNullOrWhiteSpace(decoded)) return null;
        if (decoded.Contains("..")) return null; // suspicious/ambiguous traversal -> fail closed

        // Reject double (or triple, ...) percent-encoding rather than repeatedly decoding it away.
        // A single legitimate encode/decode round-trip never leaves a residual "%XX" escape behind
        // (Arabic/Unicode bytes, encoded spaces, etc. are all fully resolved by the one UnescapeDataString
        // pass above). A path that still matches "%XX" after that single pass is therefore either
        // double-encoded or contains a coincidental "%" + 2 hex digits -- both are ambiguous, and a
        // double-encoded ".." (e.g. "%252e%252e") would otherwise decode to ".." only on a *second*
        // pass, after this traversal check has already run. Fail closed instead of decoding again.
        if (ResidualPercentEncodingPattern.IsMatch(decoded)) return null;

        return decoded.TrimEnd('/');
    }

    private static readonly Regex ResidualPercentEncodingPattern = new(@"%[0-9A-Fa-f]{2}", RegexOptions.Compiled);

    private static bool ContainsDotDotSegment(string input) =>
        input.Split('/', '\\').Any(segment => segment == ".." || segment.Equals("%2e%2e", StringComparison.OrdinalIgnoreCase));
}

// Confines a user-supplied document path (e.g. sp_download's filePath) to the configured masked
// SharePoint site, and explicitly rejects any path that falls under the secured-original site.
// GetFileByServerRelativeUrl (see SharePointClient.GetFileAsync) can resolve a server-relative
// path anywhere on the same SharePoint web application regardless of which site's REST endpoint
// issues the call, so this confinement must be enforced here in code -- it is not implied by
// which site URL the caller happens to pass to the download API. Pure/string-only so it is
// unit-testable without any live SharePoint or HTTP dependency.
public static class SharePointLocationGuard
{
    public static bool TryResolveMaskedPath(string? rawPath, string maskedSiteUrl, string secureSiteUrl, out string? serverRelativePath)
    {
        serverRelativePath = null;

        var normalized = DocumentIdentityResolver.Normalize(rawPath);
        if (normalized == null) return false; // malformed / traversal -- DocumentIdentityResolver already fails closed

        if (!TryGetSite(maskedSiteUrl, out var maskedHost, out var maskedPort, out var maskedPrefix)) return false;
        if (!TryGetSite(secureSiteUrl, out var secureHost, out var securePort, out var securePrefix)) return false;

        // An absolute input URL must target the masked site's own host/port. A different host
        // (including the secure site's host, if it differs) or an unrelated external URL is
        // rejected outright rather than silently resolved against the masked site by host-stripping.
        if (rawPath != null &&
            (rawPath.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || rawPath.StartsWith("https://", StringComparison.OrdinalIgnoreCase)))
        {
            if (!Uri.TryCreate(rawPath, UriKind.Absolute, out var abs)) return false;
            if (!string.Equals(abs.Host, maskedHost, StringComparison.OrdinalIgnoreCase) || abs.Port != maskedPort)
                return false;
        }

        // The resolved path must fall under the masked site's own path prefix (when it has one).
        if (maskedPrefix.Length > 0 &&
            !(normalized.Equals(maskedPrefix, StringComparison.OrdinalIgnoreCase) ||
              normalized.StartsWith(maskedPrefix + "/", StringComparison.OrdinalIgnoreCase)))
        {
            return false;
        }

        // Critical boundary: when the masked and secure sites share a host/port, reject any path
        // on or under the secure site's prefix outright (or, if the secure site has no distinct
        // prefix at all, treat the whole host as secure and fail closed). sp_download must never
        // become an alternative route into the secured-original library -- that is sp_reveal_original's
        // job, which applies its own independent permission check against the secure site.
        if (string.Equals(maskedHost, secureHost, StringComparison.OrdinalIgnoreCase) && maskedPort == securePort)
        {
            var underSecure = securePrefix.Length == 0 ||
                normalized.Equals(securePrefix, StringComparison.OrdinalIgnoreCase) ||
                normalized.StartsWith(securePrefix + "/", StringComparison.OrdinalIgnoreCase);
            if (underSecure) return false;
        }

        serverRelativePath = normalized;
        return true;
    }

    private static bool TryGetSite(string? siteUrl, out string host, out int port, out string pathPrefix)
    {
        host = ""; port = -1; pathPrefix = "";
        if (string.IsNullOrWhiteSpace(siteUrl)) return false;
        if (!Uri.TryCreate(siteUrl, UriKind.Absolute, out var uri)) return false;
        host = uri.Host;
        port = uri.Port;
        pathPrefix = uri.AbsolutePath.TrimEnd('/');
        return true;
    }
}

// Pure, request-agnostic helpers for grouping retrieval candidates by distinct document and
// applying a precomputed set of authorization decisions. Kept free of any SharePoint/HTTP
// dependency so the grouping/filtering logic is independently unit-testable (same convention as
// RetrievalService.SelectDiversePassages).
public static class RetrievalAuthorizationFilter
{
    // One representative candidate per distinct, resolvable document. Candidates whose identity
    // cannot be resolved unambiguously are omitted entirely (never grouped, never checked, never
    // returned) rather than guessed at.
    public static Dictionary<string, SpFileInfo> GroupDistinctDocuments(IEnumerable<SpFileInfo> candidates)
    {
        var byKey = new Dictionary<string, SpFileInfo>(StringComparer.OrdinalIgnoreCase);
        foreach (var c in candidates)
        {
            var key = DocumentIdentityResolver.Normalize(c.ServerRelativeUrl);
            if (key == null) continue;
            byKey.TryAdd(key, c);
        }
        return byKey;
    }

    // Keeps only candidates whose normalized document key maps to an explicit "true" decision.
    // Any candidate with an unresolved identity, or whose key is missing from decisionsByKey
    // (e.g. never checked), is excluded -- there is no backfill with unauthorized or unknown
    // content.
    public static List<SpFileInfo> Apply(IEnumerable<SpFileInfo> candidates, IReadOnlyDictionary<string, bool> decisionsByKey)
    {
        var kept = new List<SpFileInfo>();
        foreach (var c in candidates)
        {
            var key = DocumentIdentityResolver.Normalize(c.ServerRelativeUrl);
            if (key != null && decisionsByKey.TryGetValue(key, out var allowed) && allowed)
                kept.Add(c);
        }
        return kept;
    }
}

public class RetrievalService
{
    public sealed record Passage(string Title, string Path, string ServerRelativeUrl, string Snippet, float Score = 0);
    private readonly SharePointService _sp;
    private readonly SynonymService _synonyms;
    private readonly BertEngine? _bert;
    private readonly Qdrant.Client.QdrantClient _qdrant;
    private readonly SharePointOptions _opt;
    private readonly SpmcpServerOptions _spmcp;
    private readonly ILogger<RetrievalService> _log;
    private readonly ILoginNameMapper _loginMapper;

    public RetrievalService(SharePointService sp, SynonymService syn, BertEngine? bert, Qdrant.Client.QdrantClient qdrant, IOptions<SharePointOptions> opt, IOptions<SpmcpServerOptions> spmcpOpt, ILogger<RetrievalService> log, ILoginNameMapper loginMapper)
    { _sp = sp; _synonyms = syn; _bert = bert; _qdrant = qdrant; _opt = opt.Value; _spmcp = spmcpOpt.Value; _log = log; _loginMapper = loginMapper; }

    // caller is the identity already established by the McpUser-authenticated request (see
    // ICallerContextProvider / CallerContext) -- never a value sourced from an MCP tool
    // parameter. Passing a null caller always yields zero results (fail closed).
    public async Task<IReadOnlyList<Passage>> RetrieveAsync(string question, string libraryTitle, int topDocs, int topPassages, CallerContext? caller, CancellationToken ct)
    {
        _log.LogInformation($"[SEARCH START] Processing: '{question}'");

        var terms = TokenizeAndExpand(question);
        var kql = BuildSafeKql(terms);

        // 1. Pre-calculate AI Vector for the Question
        float[]? qVector = null;
        if (_bert != null) { try { qVector = _bert.GenerateEmbedding(question); _log.LogInformation("[AI ENGINE] Vectorized."); } catch { /* fail safe */ } }

        // --- DEFINE PARALLEL SEARCH TASKS ---

        // A. Lexical Search (SharePoint KQL)
        var spTask = _sp.SearchFilesAsync(kql, 100, ct);

        // B. Semantic Search (Qdrant)
        // Fixed top-40 window regardless of topPassages: per-file diversity below depends on this
        // window not being dominated by a single long document before the cap is even applied.
        var qdrantTask = (qVector != null)
            ? SearchVectorsAsync(qVector, 40, ct) // Call the helper using the new Qdrant Client
            : Task.FromResult(new List<SpFileInfo>());

        // 2. Await both searches in parallel
        await Task.WhenAll(spTask, qdrantTask);

        // SearchVectorsAsync already caps at 2 hits per payload.url (highest-scoring two).
        // Apply the same cap to the SharePoint KQL hits, which are already relevance-ordered.
        var spResults = CapPerFile(spTask.Result, 2);
        var qdrantResults = qdrantTask.Result;

        // 3. Merge Results (Union)
        var combinedFiles = new Dictionary<string, SpFileInfo>();

        // Use Path as the key for uniqueness (Prevents double downloading the same file)
        foreach (var f in spResults) combinedFiles.TryAdd(f.Path, f);
        foreach (var f in qdrantResults) combinedFiles.TryAdd(f.Path, f);

        var results = combinedFiles.Values.ToList();

        _log.LogInformation($"[HYBRID SEARCH] Candidates: {spResults.Count} SP files + {qdrantResults.Count} Vector files = {combinedFiles.Count} unique.");

        // Permission gate: every candidate (from both Qdrant and SharePoint KQL -- the KQL branch
        // runs under the service account and is NOT security-trimmed for the caller) must be
        // authorized for the authenticated caller before any content is downloaded or scored.
        // Fails closed: no caller, no mapped SharePoint login, or any per-document check failure
        // all result in that document being excluded, never backfilled with unauthorized content.
        var corrId = Guid.NewGuid().ToString("N").Substring(0, 8);
        results = await FilterAuthorizedAsync(results, caller, corrId, ct);
        if (results.Count == 0)
        {
            _log.LogInformation("[RETRIEVE AUTHZ] corr={CorrId} result=no-authorized-candidates", corrId);
            return Array.Empty<Passage>();
        }

        var passages = new ConcurrentBag<Passage>();
        var maxConcurrency = 4;
        using var gate = new SemaphoreSlim(maxConcurrency);

        // 4. Download & Score
        var tasks = results.Select(async r => {
            await gate.WaitAsync(ct);
            try
            {
                var text = await _sp.DownloadTextAsync(r.ServerRelativeUrl, _opt.SiteUrl, ct);
                if (string.IsNullOrWhiteSpace(text)) return;

                foreach (var pText in Chunk(text, 1000))
                {
                    float finalScore = SemanticScore(new Passage(r.Title, r.Path, r.ServerRelativeUrl, pText), terms);

                    // Add AI/BERT Reranking
                    if (qVector != null)
                    {
                        var dVector = _bert!.GenerateEmbedding(pText);
                        var sim = CosineSimilarity(qVector, dVector);

                        // Content-First Boosting Logic
                        if (sim > 0.85) finalScore += 200;
                        else if (sim > 0.6) finalScore += 100;
                        else if (sim > 0.4) finalScore += 20;
                    }

                    passages.Add(new Passage(r.Title, r.Path, r.ServerRelativeUrl, pText, finalScore));
                }
            }
            catch (Exception ex) { _log.LogError($"[EXTRACT ERROR] {r.Title}: {ex.Message}"); }
            finally { gate.Release(); }
        });
        await Task.WhenAll(tasks);

        // 5. Final Sort & Return: diversify across distinct files so a handful of long documents
        // cannot fill every slot and crowd out single-chunk documents that only have one match.
        var finalResults = SelectDiversePassages(passages, topPassages);

        var qLogSnippet = question.Length > 40 ? question.Substring(0, 40) : question;
        _log.LogInformation("[RETRIEVE] q='{Query}' qdrantHits={QdrantHits} kqlHits={KqlHits} files={Files} returned={Returned}",
            qLogSnippet, qdrantResults.Count, spResults.Count, combinedFiles.Count, finalResults.Count);

        _log.LogInformation($"[SEARCH DONE] Returning {finalResults.Count} passages.");
        return finalResults;
    }

    // Resolves the caller's SharePoint login and checks permission once per distinct candidate
    // document (via RetrievalAuthorizationFilter.GroupDistinctDocuments), then keeps only the
    // candidates belonging to an authorized document. Applied identically to both the Qdrant and
    // SharePoint KQL branches, since neither is security-trimmed for the specific caller today.
    // Checks are made against the masked site (_opt.SiteUrl) -- the library these candidates were
    // actually indexed/retrieved from -- never the secure site, so masked/secure permission
    // differences are respected rather than silently overridden.
    private async Task<List<SpFileInfo>> FilterAuthorizedAsync(List<SpFileInfo> candidates, CallerContext? caller, string corrId, CancellationToken ct)
    {
        var sw = System.Diagnostics.Stopwatch.StartNew();

        if (caller == null)
        {
            _log.LogWarning("[RETRIEVE AUTHZ] corr={CorrId} reason=no-caller-identity", corrId);
            return new List<SpFileInfo>();
        }

        var spLogin = _loginMapper.MapUpnToLogin(caller.Upn);
        if (string.IsNullOrEmpty(spLogin))
        {
            _log.LogWarning("[RETRIEVE AUTHZ] corr={CorrId} oid={Oid} reason=login-mapping-failed", corrId, caller.Oid);
            return new List<SpFileInfo>();
        }

        var distinctDocs = RetrievalAuthorizationFilter.GroupDistinctDocuments(candidates);

        var decisions = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
        var failureCategories = new List<string>();
        foreach (var kv in distinctDocs)
        {
            bool allowed;
            try
            {
                allowed = await _sp.UserCanReadAsync(kv.Value.ServerRelativeUrl, spLogin, _opt.SiteUrl, ct);
                if (!allowed) failureCategories.Add("denied-or-error");
            }
            catch
            {
                // Defense in depth: UserCanReadAsync already fails closed internally, but never
                // let an unexpected exception here propagate into "treated as authorized".
                allowed = false;
                failureCategories.Add("check-threw");
            }
            decisions[kv.Key] = allowed;
        }

        var kept = RetrievalAuthorizationFilter.Apply(candidates, decisions);

        sw.Stop();
        var authorizedCount = decisions.Values.Count(v => v);
        _log.LogInformation(
            "[RETRIEVE AUTHZ] corr={CorrId} distinctDocs={Distinct} checks={Checks} authorized={Authorized} excluded={Excluded} passagesEligible={Eligible} durationMs={DurationMs} failureCategories={Categories}",
            corrId, distinctDocs.Count, distinctDocs.Count, authorizedCount, distinctDocs.Count - authorizedCount,
            kept.Count, sw.ElapsedMilliseconds, failureCategories.Count == 0 ? "none" : string.Join(",", failureCategories.Distinct()));

        return kept;
    }

    // Per-file diversity over the final candidate passages: keep at most the two highest-scoring
    // chunks per file, then fill topPassages by taking the best chunk from each distinct file
    // (descending score) before using any file's second chunk. This guarantees up to topPassages
    // distinct files are represented whenever that many files have at least one hit, instead of a
    // handful of long documents (many high-scoring chunks each) crowding out single-chunk files.
    // Static + pure so it is unit-testable without constructing the whole service.
    public static List<Passage> SelectDiversePassages(IEnumerable<Passage> passages, int topPassages)
    {
        var byFile = passages
            .GroupBy(p => p.ServerRelativeUrl)
            .Select(g => g.OrderByDescending(p => p.Score).Take(2).ToList())
            .ToList();

        var firstChoice = byFile.Select(g => g[0]).OrderByDescending(p => p.Score).ToList();
        var secondChoice = byFile.Where(g => g.Count > 1).Select(g => g[1]).OrderByDescending(p => p.Score).ToList();

        var result = firstChoice.Take(topPassages).ToList();
        if (result.Count < topPassages)
        {
            result.AddRange(secondChoice.Take(topPassages - result.Count));
        }
        return result;
    }

    // Applies a per-file hit cap to a relevance-ordered candidate list (keeps the first N
    // occurrences per ServerRelativeUrl, i.e. the highest-scoring ones when the input is already
    // sorted by relevance, as both the SharePoint KQL and Qdrant results are).
    private static List<SpFileInfo> CapPerFile(IEnumerable<SpFileInfo> items, int maxPerFile)
    {
        var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var kept = new List<SpFileInfo>();
        foreach (var item in items)
        {
            var key = item.ServerRelativeUrl;
            counts.TryGetValue(key, out var count);
            if (count >= maxPerFile) continue;
            counts[key] = count + 1;
            kept.Add(item);
        }
        return kept;
    }

    // --- HELPER METHOD (MUST BE ADDED TO RetrievalService.cs) ---


    // Inside RetrievalService.cs

    //private async Task<List<SpFileInfo>> SearchVectorsAsync(float[] queryVector, int limit, CancellationToken ct)
    //{
    //    const string COLLECTION_NAME = "sharepoint_docs"; // Must match Indexer service
    //    try
    //    {
    //        // FIX: Use the most basic POSITIONAL overload to prevent named argument conflicts.
    //        // This is guaranteed to pass the vector data and collection name correctly.
    //        var results = await _qdrant.SearchAsync(
    //            COLLECTION_NAME,
    //            queryVector,
    //            limit: (ulong)limit,
    //            cancellationToken: ct
    //        );

    //        // NOTE: If the above call still fails to return the payload metadata (filename, path),
    //        // you must revert the Qdrant.Client package to an older version (e.g., 1.2.0 or 1.1.0)
    //        // or check the documentation for the specific version you installed.

    //        // The logic below assumes Payload is returned:
    //        // FIX: Ensure the keys used here match the keys stored by the Indexer (e.g., 'url' instead of 'path')
    //        return results.Select(scoredPoint => new SpFileInfo(
    //            // Key 1: Title (Stored as filename)
    //            scoredPoint.Payload["filename"].StringValue,

    //            // Key 2: Path (We stored this in Qdrant as 'url')
    //            scoredPoint.Payload["url"].StringValue,     // <--- CORRECTED KEY MAPPING

    //            // Key 3: ServerRelativeUrl (We stored this in Qdrant as 'url')
    //            scoredPoint.Payload["url"].StringValue      // <--- CORRECTED KEY MAPPING
    //        )).ToList();
    //    }
    //    catch (Exception ex)
    //    {
    //        _log.LogError($"[QDRANT FAIL] Vector search failed: {ex.Message}. Falling back to Keyword only.");
    //        return new List<SpFileInfo>();
    //    }
    //}
    private async Task<List<SpFileInfo>> SearchVectorsAsync(float[] queryVector, int limit, CancellationToken ct)
    {
        var COLLECTION_NAME = _spmcp.QdrantCollection;
        try
        {
            // 1. Execute Search
            var results = await _qdrant.SearchAsync(
                COLLECTION_NAME,
                queryVector,
                limit: (ulong)limit,
                cancellationToken: ct
            );

            // 2. Safe Payload Extraction (Defensive)
            // Group raw hits by payload.url and keep at most the two highest-scoring chunks per
            // file, so a single long document can't consume the whole top-N hit window and crowd
            // out genuinely-matching single-chunk documents.
            var perFileCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var validResults = new List<SpFileInfo>();

            foreach (var point in results.OrderByDescending(p => p.Score))
            {
                // Check for Title keys
                string title = point.Payload.ContainsKey("filename") ? point.Payload["filename"].StringValue :
                               point.Payload.ContainsKey("Title") ? point.Payload["Title"].StringValue : "Unknown";

                // Check for Path keys (Try 'url', 'path', then 'ServerRelativeUrl')
                string url = point.Payload.ContainsKey("url") ? point.Payload["url"].StringValue :
                             point.Payload.ContainsKey("path") ? point.Payload["path"].StringValue :
                             point.Payload.ContainsKey("ServerRelativeUrl") ? point.Payload["ServerRelativeUrl"].StringValue : "";

                if (string.IsNullOrEmpty(url)) continue;

                perFileCounts.TryGetValue(url, out var count);
                if (count >= 2) continue;
                perFileCounts[url] = count + 1;

                validResults.Add(new SpFileInfo(title, url, url));
            }

            return validResults;
        }
        catch (Exception ex)
        {
            _log.LogError($"[QDRANT FAIL] {ex.Message}");
            return new List<SpFileInfo>();
        }
    }

    private IEnumerable<string> TokenizeAndExpand(string q)
    {
        var tokens = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        // Split by punctuation to fix "Smart_Watch"
        var raw = q.Split(new[] { ' ', '?', '.', ',', '(', ')', '[', ']', '!', '-', ';', ':', '_' }, StringSplitOptions.RemoveEmptyEntries);
        foreach (var w in raw) { if (w.Length > 2) tokens.Add(w); }
        foreach (var kvp in _synonyms.Map)
        {
            if (q.Contains(kvp.Key, StringComparison.OrdinalIgnoreCase)) { foreach (var v in kvp.Value) tokens.Add(v); }
        }
        var list = tokens.Take(30).ToList();
        _log.LogInformation($"[TOKENS] Terms: {string.Join(", ", list)}");
        return list;
    }

    private string BuildSafeKql(IEnumerable<string> terms)
    {
        //  var clauses = terms.Select(t => $"(Title:*{t}* OR FileName:*{t}* OR \"{t}\")");
        var clauses = terms.Select(t => $"(Title:*{t}* OR FileName:*{t}* OR \"{t}\" OR {t})");
        var body = string.Join(" OR ", clauses);
        return string.IsNullOrWhiteSpace(body) ? "(IsDocument:True)" : $"(IsDocument:True) AND ({body})";
    }

    private int SemanticScore(Passage p, IEnumerable<string> terms)
    {
        var noise = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "guidelines", "eligibility", "standard", "manual", "handbook", "agreement", "policy", "guide", "rulebook", "procedure", "protocol", "instruction", "document", "file", "download", "search", "find", "what", "where", "when", "how", "can", "do", "we", "have", "for", "in", "of", "the", "a", "to", "and", "or", "is", "are", "compliance", "response", "rfp", "proposal", "template" };
        try
        {
            int score = 0;
            var title = (p.Title ?? "").ToLowerInvariant();

            // Robust Filename Extraction
            var rawName = "";
            if ((p.Path ?? "").Contains("/")) rawName = p.Path.Substring(p.Path.LastIndexOf('/') + 1);
            else rawName = Path.GetFileName(p.Path ?? "");
            var filenameClean = rawName.ToLowerInvariant().Replace("_", " ").Replace("-", " ").Replace(".", " ");

            foreach (var t in terms)
            {
                if (string.IsNullOrWhiteSpace(t) || t.Length < 2) continue;
                if (noise.Contains(t)) continue;
                var term = t.ToLowerInvariant();
                if (title.Contains(term) || filenameClean.Contains(term))
                {
                    score += 50;
                    if (score > 20) _log.LogInformation($"[SCORE MATCH] Doc '{p.Title}' hit title term '{term}'");
                }
                if ((p.Snippet ?? "").ToLowerInvariant().Contains(term)) score += 10;
            }
            return score <= 0 ? 1 : score;
        }
        catch { return 0; }
    }

    // RESTORED: Structure-Aware Chunking with Heavy Overlap
    private IEnumerable<string> Chunk(string text, int maxChars)
    {
        if (string.IsNullOrWhiteSpace(text)) yield break;
        var sections = text.Replace("\r", "").Split(new[] { "\n## " }, StringSplitOptions.RemoveEmptyEntries);
        foreach (var rawSec in sections)
        {
            string sec = rawSec.StartsWith("##") ? rawSec : "## " + rawSec;
            if (sec.Length <= maxChars) { yield return sec; continue; }
            int start = 0;
            while (start < sec.Length)
            {
                int length = Math.Min(maxChars, sec.Length - start);
                yield return sec.Substring(start, length).Trim();
                if (start + length >= sec.Length) break;
                start = Math.Max(start + length - 200, start + 1); // Heavy overlap for safety
            }
        }
    }

    private static float CosineSimilarity(float[] A, float[] B)
    {
        float dot = 0, nA = 0, nB = 0;
        for (int i = 0; i < A.Length; i++) { dot += A[i] * B[i]; nA += A[i] * A[i]; nB += B[i] * B[i]; }
        return nA == 0 || nB == 0 ? 0 : dot / ((float)Math.Sqrt(nA) * (float)Math.Sqrt(nB));
    }
}

// ------------------------------------------------------------
// 5. MCP TOOLS
// ------------------------------------------------------------
[McpServerToolType]
public sealed class SharePointTools
{
    private readonly RetrievalService _retrieval;
    private readonly SharePointService _sp;
    private readonly SecureLinkService _secureLink;
    private readonly IOptions<SharePointOptions> _opt;
    private readonly IOptions<SpmcpServerOptions> _spmcp;
    private readonly ILogger<SharePointTools> _log;
    private readonly ICallerContextProvider _caller;
    private readonly ILoginNameMapper _loginMapper;

    public SharePointTools(RetrievalService ret, SharePointService sp, SecureLinkService link, IOptions<SharePointOptions> opt, IOptions<SpmcpServerOptions> spmcp, ILogger<SharePointTools> log, ICallerContextProvider caller, ILoginNameMapper loginMapper)
    { _retrieval = ret; _sp = sp; _secureLink = link; _opt = opt; _spmcp = spmcp; _log = log; _caller = caller; _loginMapper = loginMapper; }

    // Used by sp_download's bare-filename convenience logic: a path's final segment carries any
    // extension at all (not specifically one of the supported ones) -- an unambiguous signal that
    // the caller already specified the exact file they want, so no default extension should be
    // appended, regardless of which extension it is.
    internal static bool HasAnyExtension(string path)
    {
        var ext = Path.GetExtension(path);
        return !string.IsNullOrEmpty(ext) && ext.Length > 1;
    }

    // Helper to sanitize and format the URL correctly
    private string GetValidUrl(string path, string siteUrl)
    {
        // 1. Ensure we have a full URL (Handle relative paths from Qdrant/SharePoint)
        string fullUrl = path.StartsWith("http", StringComparison.OrdinalIgnoreCase)
            ? path
            : $"{siteUrl.TrimEnd('/')}/{path.TrimStart('/')}";

        // 2. Ensure spaces are encoded as %20, NOT tildes (~)
        // We replace tildes just in case they crept in from the indexer, and ensure spaces are valid.
        return fullUrl.Replace("~", "%20").Replace(" ", "%20");
    }
    [McpServerTool(Name = "sp_retrieve")]
    [Description("Searches the internal SharePoint document library using a Hybrid Engine (Keyword + Vector). Use this for ALL user questions to find relevant documents, policies, contracts, and technical specifications.")]
    // Tuned: 4 Passages is the sweet spot for Memory vs Accuracy
    public async Task<object> RetrieveAsync([Description("The user's natural language question (e.g., 'When was Relecloud founded?' or 'Waterproof watch specs').")] string question,
        [Description("Number of top documents to retrieve. Default is 4.")]  int topPassages = 4, CancellationToken ct = default)
    {
        _log.LogInformation($"[TOOL CALL] Copilot asked: '{question}'");
        try
        {
            // Caller identity always comes from the authenticated request context (never a tool
            // parameter) so retrieval can be trimmed to only what this specific user is
            // authorized to read in SharePoint. Identity-resolution failure is treated the same
            // as "no accessible matching documents" below -- neither discloses whether the
            // failure was an identity problem or a genuine lack of authorized results.
            CallerContext? caller;
            try { caller = _caller.GetRequired(); }
            catch (Exception ex)
            {
                _log.LogWarning($"[RETRIEVE DENY] reason=unauthenticated: {ex.Message}");
                caller = null;
            }

            // 100 docs from SP to find outliers
            var results = caller == null
                ? Array.Empty<RetrievalService.Passage>()
                : await _retrieval.RetrieveAsync(question, "Documents", 100, topPassages, caller, ct);

            if (results.Count == 0)
            {
                return new
                {
                    ok = true,
                    results = Array.Empty<object>(),
                    message = "No accessible matching documents were found."
                };
            }

            return new
            {
                ok = true,
                results = results.Select(r => new
                {
                    title = r.Title,
                    // FIX: Check if Path is already a full URI, if not, construct it correctly
                    // This prevents the 'Invalid URI' crash on unexpected path formats.
                    uri = GetValidUrl(r.Path, _opt.Value.SiteUrl),
                    content = r.Snippet
                })
            };
        }
        catch (Exception ex) { _log.LogError($"[TOOL ERROR] {ex.Message}"); return new { ok = false, error = ex.Message }; }
    }

    [McpServerTool(Name = "sp_reveal_original")]
    [Description("Retrieves the unmasked original document. If a specific question context is provided, it extracts only the relevant section.")]
    public async Task<object> RevealOriginalAsync(
    [Description("Full URL of masked file")] string filePath,
    [Description("The user's specific question or keywords to focus on (e.g., 'passport number')")] string context = "",
    CancellationToken ct = default)
    {
        try
        {
            // 1. Standard Path Normalization
            filePath = filePath.Replace("~", "%20").Replace(" ", "%20");
            var maskedSite = _opt.Value.SiteUrl;
            var secureSite = _opt.Value.SecureSiteUrl;

            string inputFullUrl = filePath.StartsWith("http") ? filePath : new Uri(new Uri(maskedSite), filePath).ToString();
            if (!inputFullUrl.Contains(maskedSite, StringComparison.OrdinalIgnoreCase))
                return new { ok = false, error = "File is not from the masked library." };

            var secureFullUrl = inputFullUrl.Replace(maskedSite, secureSite, StringComparison.OrdinalIgnoreCase);

            // 2. Permission gate — resolve the caller and check SharePoint read access BEFORE downloading
            // any secure content, so a denied caller never causes the original document to be fetched.
            var caller = _caller.GetRequired();

            var spLogin = _loginMapper.MapUpnToLogin(caller.Upn);
            if (spLogin == null)
            {
                _log.LogWarning("[DENY] oid={Oid} file={Url} reason=login-mapping-failed", caller.Oid, secureFullUrl);
                return new { ok = false, error = "Caller identity could not be mapped to SharePoint" };
            }

            var fileServerRelativeUrl = new Uri(secureFullUrl).AbsolutePath;
            var canRead = await _sp.UserCanReadAsync(fileServerRelativeUrl, spLogin, ct);
            if (!canRead)
            {
                _log.LogWarning("[DENY] oid={Oid} file={Url}", caller.Oid, secureFullUrl);
                return new { ok = false, error = "You do not have permission to view the original document" };
            }

            _log.LogInformation($"[SHADOW] Downloading Secure Doc: {secureFullUrl}");

            // 3. Download the FULL Secure Text
            var fullSecureText = await _sp.DownloadTextAsync(secureFullUrl, _opt.Value.SecureSiteUrl, ct);

            // 4. THE UPGRADE: Contextual Extraction
            // If we have a context (e.g., "passport"), filter the text.
            string displayText = fullSecureText;

            if (!string.IsNullOrWhiteSpace(context))
            {
                displayText = ExtractRelevantSnippet(fullSecureText, context);
                _log.LogInformation($"[SMART REVEAL] Extracted snippet for '{context}'");
            }

            // 5. Store the (Potentially Shortened) Data, bound to the calling user and single-use.
            var id = _secureLink.StoreData(displayText, caller.Oid, secureFullUrl);

            // 5. Return the Link
            var url = $"{_opt.Value.PublicUrl.TrimEnd('/')}/{_spmcp.Value.SecurePathPrefix.Trim('/')}/{id}";
            _log.LogInformation("[REVEAL] oid={Oid} upn={Upn} file={Url} linkId={Id}", caller.Oid, caller.Upn, secureFullUrl, id);
            return new { ok = true, message = "Secure content retrieved.", secure_link = url };
        }
        catch (Exception ex)
        {
            _log.LogError($"[SHADOW FAILURE] {ex.Message}");
            return new { ok = false, error = ex.Message };
        }
    }

    // --- NEW HELPER METHOD ---
    private string ExtractRelevantSnippet(string text, string query)
    {
        // 1. If document is short (e.g., < 4000 chars / ~2 pages), show EVERYTHING.
        // This guarantees we never miss the context for transactional docs like SWIFT/KYC.
        if (text.Length < 4000) return text;

        var lines = text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        var queryTerms = query.ToLowerInvariant().Split(' ', StringSplitOptions.RemoveEmptyEntries)
                              .Where(t => t.Length > 3 && !t.Contains("what") && !t.Contains("is")).ToList();

        if (!queryTerms.Any()) return text;

        var relevantSection = new StringBuilder();
        relevantSection.AppendLine("🔒 SECURE DATA EXTRACT (Contextual View)\n----------------------------------------");

        var includedLines = new HashSet<int>(); // Track lines to avoid duplicates
        bool foundAny = false;

        for (int i = 0; i < lines.Length; i++)
        {
            // If line matches a keyword
            if (queryTerms.Any(t => lines[i].Contains(t, StringComparison.OrdinalIgnoreCase)))
            {
                // 2. CAPTURE HUGE CONTEXT: 15 lines before and 20 lines after.
                // This grabs whole paragraphs/tables around the match.
                int start = Math.Max(0, i - 15);
                int end = Math.Min(lines.Length - 1, i + 20);

                for (int k = start; k <= end; k++)
                {
                    if (includedLines.Add(k)) // Only add if not already included
                    {
                        // Visual Marker for the exact hit line
                        if (k == i) relevantSection.Append(">>> ");
                        relevantSection.AppendLine(lines[k]);
                    }
                }
                relevantSection.AppendLine("\n[...]\n"); // Separator between hits
                foundAny = true;
            }
        }

        // If we found nothing specific, fallback to the first 3000 chars to be safe
        if (!foundAny) return text.Substring(0, 3000);

        return relevantSection.ToString();
    }
    //private string ExtractRelevantSnippet(string text, string query)
    //{
    //    // Simple Logic: Split by lines, find lines containing keywords.
    //    // Better Logic: Return the matching line + 2 lines before/after for context.

    //    var lines = text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
    //    var queryTerms = query.ToLowerInvariant().Split(' ', StringSplitOptions.RemoveEmptyEntries)
    //                          .Where(t => t.Length > 3 && !t.Contains("what") && !t.Contains("is")) // Filter noise
    //                          .ToList();

    //    if (!queryTerms.Any()) return text; // No valid keywords, return full text

    //    var relevantSection = new StringBuilder();
    //    relevantSection.AppendLine("🔒 SECURE DATA EXTRACT\n---------------------------");

    //    bool found = false;
    //    for (int i = 0; i < lines.Length; i++)
    //    {
    //        var line = lines[i];
    //        // If line matches any specific keyword (e.g., "Passport")
    //        if (queryTerms.Any(t => line.Contains(t, StringComparison.OrdinalIgnoreCase)))
    //        {
    //            // Capture Context (Previous line, Current line, Next line)
    //            if (i > 0) relevantSection.AppendLine(lines[i - 1]);
    //            relevantSection.AppendLine($"--> {line.ToUpper()}"); // Highlight the match
    //            if (i < lines.Length - 1) relevantSection.AppendLine(lines[i + 1]);

    //            relevantSection.AppendLine("---------------------------\n");
    //            found = true;
    //        }
    //    }

    //    if (!found) return text; // Fallback to full doc if keyword not found
    //    return relevantSection.ToString();
    //}
    [McpServerTool(Name = "sp_download")]
    [Description("Downloads the raw text content of a specific file path from SharePoint. Useful if the AI needs to read a full policy document to answer a complex question.")]
    public async Task<object> DownloadAsync(string filePath, CancellationToken ct)
    {
        _log.LogInformation("[TOOL CALL] Download requested.");
        try
        {
            // Caller identity always comes from the authenticated request context (never the
            // filePath tool parameter), same convention as sp_retrieve/sp_reveal_original. A
            // generic "Access denied." is returned for every pre-download failure category below
            // (unauthenticated, unmapped user, out-of-scope path, permission denied) so the
            // response never discloses which specific reason caused the denial.
            CallerContext caller;
            try { caller = _caller.GetRequired(); }
            catch (Exception ex)
            {
                _log.LogWarning($"[DOWNLOAD DENY] reason=unauthenticated: {ex.Message}");
                return new { ok = false, error = "Access denied." };
            }

            string targetPath = filePath;
            if (!filePath.Contains("/") && !filePath.StartsWith("http", StringComparison.OrdinalIgnoreCase)) targetPath = $"/Shared Documents/{filePath}";
            // Only a genuinely bare filename (no extension at all) is unambiguous enough to default
            // to .docx. A filename that already ends in a supported extension (.docx/.pdf/.xlsx/.pptx)
            // must be left untouched -- previously ANY path not already ending in ".docx" got ".docx"
            // appended, silently corrupting e.g. "Report.pdf" into "Report.pdf.docx". A filename with
            // some other extension is also left as-is rather than guessed at.
            if (!HasAnyExtension(targetPath)) targetPath += ".docx";

            // Confine to the masked site and explicitly reject anything resolving into the
            // secured-original library: direct downloads must never substitute for the
            // sp_reveal_original workflow, which applies its own independent permission check
            // against the secure site and binds content to a single-use, owner-bound link.
            if (!SharePointLocationGuard.TryResolveMaskedPath(targetPath, _opt.Value.SiteUrl, _opt.Value.SecureSiteUrl, out var serverRelativePath) || serverRelativePath == null)
            {
                _log.LogWarning("[DOWNLOAD DENY] oid={Oid} reason=invalid-or-out-of-scope-path", caller.Oid);
                return new { ok = false, error = "Access denied." };
            }

            var spLogin = _loginMapper.MapUpnToLogin(caller.Upn);
            if (string.IsNullOrEmpty(spLogin))
            {
                _log.LogWarning("[DOWNLOAD DENY] oid={Oid} reason=login-mapping-failed", caller.Oid);
                return new { ok = false, error = "Access denied." };
            }

            bool canRead;
            try
            {
                canRead = await _sp.UserCanReadAsync(serverRelativePath, spLogin, _opt.Value.SiteUrl, ct);
            }
            catch
            {
                // Defense in depth: UserCanReadAsync already fails closed internally, but never
                // let an unexpected exception here propagate into "treated as authorized".
                canRead = false;
            }
            if (!canRead)
            {
                _log.LogWarning("[DOWNLOAD DENY] oid={Oid} reason=not-authorized", caller.Oid);
                return new { ok = false, error = "Access denied." };
            }

            // alreadyNormalized: true -- serverRelativePath is the exact canonical identity that
            // UserCanReadAsync was just checked against; the download must use that same string
            // verbatim (only segment-escaped for transport), never re-decoded, so the authorized
            // document and the downloaded document can never diverge.
            var text = await _sp.DownloadTextAsync(serverRelativePath, _opt.Value.SiteUrl, ct, alreadyNormalized: true);
            _log.LogInformation("[DOWNLOAD OK] oid={Oid}", caller.Oid);
            return new { ok = true, file_name = Path.GetFileName(serverRelativePath), content = text.Length > 20000 ? text[..20000] : text };
        }
        catch (Exception ex) { _log.LogError($"[DOWNLOAD FAIL] {ex.Message}"); return new { ok = false, error = "File not found." }; }
    }

    [McpServerTool(Name = "sp_list_files")]
    public async Task<object> ListFilesAsync(CancellationToken ct)
    {
        // Same authenticated-caller + permission-trimmed pipeline as sp_retrieve: listing files
        // must not reveal documents the caller is not authorized to read.
        CallerContext? caller;
        try { caller = _caller.GetRequired(); }
        catch (Exception ex)
        {
            _log.LogWarning($"[LIST FILES DENY] reason=unauthenticated: {ex.Message}");
            caller = null;
        }

        var results = caller == null
            ? Array.Empty<RetrievalService.Passage>()
            : await _retrieval.RetrieveAsync("IsDocument:True", "Documents", 20, 1, caller, ct);
        return new { ok = true, files = results.Select(r => new { name = r.Title, path = r.Path }).ToList() };
    }

    [McpServerTool(Name = "sp_diag")]
    [Description("Runs a diagnostic check on the system components (SharePoint connection, Qdrant database, AI Model) to verify health and connectivity.")]
    public async Task<object> DiagAsync(CancellationToken ct)
    {
        try { return new { ok = true, user = await _sp.GetCurrentUserAsync(ct) }; } catch (Exception ex) { return new { ok = false, error = ex.Message }; }
    }
}

// ------------------------------------------------------------
// 6. SHAREPOINT SERVICE (Fixed JSON & Digest)
// ------------------------------------------------------------
public sealed class SharePointOptions { public string SiteUrl { get; set; } = ""; public string SecureSiteUrl { get; set; } = ""; public string? PublicUrl { get; set; } public string? Domain { get; set; } public string? Username { get; set; } public string? Password { get; set; } public string DefaultLibraryTitle { get; set; } = "Documents"; }

// Configuration section "Spmcp": validated at startup (ValidateDataAnnotations + ValidateOnStart) so a
// missing key fails fast with a clear message instead of silently falling back to a hardcoded value.
public sealed class SpmcpServerOptions
{
    [Required] public string PublicUrl { get; set; } = "";
    [Required] public string MaskedSiteUrl { get; set; } = "";
    [Required] public string SecureSiteUrl { get; set; } = "";
    [Required] public string QdrantHost { get; set; } = "";
    [Range(1, 65535)] public int QdrantPort { get; set; }
    [Required] public string QdrantCollection { get; set; } = "";
    [Range(1, int.MaxValue)] public int EmbeddingDimension { get; set; }
    [Required] public string SecurePathPrefix { get; set; } = "/secure-view";

    // Stage 5: used by ILoginNameMapper to turn a caller's UPN into a SharePoint claims login name.
    // Not [Required]: an empty/unmapped domain is a legitimate "mapping not possible" outcome, not a startup failure.
    public string LoginNameFormat { get; set; } = "i:0#.w|{DOMAIN}\\{SAM}";
    public Dictionary<string, string> UpnDomainToNetbios { get; set; } = new();
}

public interface ILoginNameMapper
{
    string? MapUpnToLogin(string? upn);
}

public sealed class ConfigLoginNameMapper : ILoginNameMapper
{
    private readonly SpmcpServerOptions _opt;
    public ConfigLoginNameMapper(IOptions<SpmcpServerOptions> opt) => _opt = opt.Value;

    public string? MapUpnToLogin(string? upn)
    {
        if (string.IsNullOrWhiteSpace(upn)) return null;
        var at = upn.IndexOf('@');
        if (at <= 0 || at == upn.Length - 1) return null;

        var sam = upn.Substring(0, at);
        var domain = upn.Substring(at + 1);

        string? netbios = null;
        foreach (var kv in _opt.UpnDomainToNetbios)
        {
            if (string.Equals(kv.Key, domain, StringComparison.OrdinalIgnoreCase)) { netbios = kv.Value; break; }
        }
        if (netbios == null) return null;

        var format = string.IsNullOrWhiteSpace(_opt.LoginNameFormat) ? "i:0#.w|{DOMAIN}\\{SAM}" : _opt.LoginNameFormat;
        return format.Replace("{DOMAIN}", netbios).Replace("{SAM}", sam);
    }
}

public sealed class SharePointClient
{
    private readonly HttpClient _http;
    public SharePointClient(HttpClient http) => _http = http;

    public async Task<JsonDocument> GetAsync(string url, CancellationToken ct)
    {
        using var resp = await _http.GetAsync(url, ct);
        await EnsureSuccess(resp, url);
        return await JsonDocument.ParseAsync(await resp.Content.ReadAsStreamAsync(ct), cancellationToken: ct);
    }

    private async Task<string> GetFormDigestAsync(CancellationToken ct)
    {
        try
        {
            var request = new HttpRequestMessage(HttpMethod.Post, "_api/contextinfo");
            request.Content = new StringContent("", Encoding.UTF8, "application/json");
            using var resp = await _http.SendAsync(request, ct);
            if (!resp.IsSuccessStatusCode) return "";
            var json = await JsonDocument.ParseAsync(await resp.Content.ReadAsStreamAsync(ct));
            return json.RootElement.GetProperty("d").GetProperty("GetContextWebInformation").GetProperty("FormDigestValue").GetString() ?? "";
        }
        catch { return ""; }
    }

    public async Task<JsonDocument> PostQueryAsync(object payload, CancellationToken ct)
    {
        var digest = await GetFormDigestAsync(ct);
        var json = JsonSerializer.Serialize(payload);
        var request = new HttpRequestMessage(HttpMethod.Post, "_api/search/postquery");
        request.Content = new StringContent(json, Encoding.UTF8, "application/json");
        if (!string.IsNullOrEmpty(digest)) request.Headers.Add("X-RequestDigest", digest);
        using var resp = await _http.SendAsync(request, ct);
        await EnsureSuccess(resp, "postquery");
        return await JsonDocument.ParseAsync(await resp.Content.ReadAsStreamAsync(ct), cancellationToken: ct);
    }

    // alreadyNormalized: when true, fileUrl is the exact, already-decoded canonical server-relative
    // path produced by DocumentIdentityResolver/SharePointLocationGuard (the same string the caller's
    // permission check was performed against). In that case the path must NOT be decoded again here --
    // a second Uri.UnescapeDataString/re-parse pass could turn a residual escape sequence into
    // different characters (e.g. a traversal segment) than what authorization actually validated,
    // letting the download target silently diverge from the authorized document identity. The path
    // is only split and percent-re-escaped per segment for HTTP transport, which does not change its
    // decoded identity. Defaults to false to preserve existing behavior for callers (retrieval content
    // fetch, sp_reveal_original) that still pass a not-yet-normalized/absolute URL.
    public async Task<Stream> GetFileAsync(string fileUrl, string? siteBaseUrl, CancellationToken ct, bool alreadyNormalized = false)
    {
        var apiRoot = !string.IsNullOrEmpty(siteBaseUrl) ? siteBaseUrl.TrimEnd('/') : _http.BaseAddress?.ToString().TrimEnd('/') ?? "";

        string serverRelativePath;
        if (alreadyNormalized)
        {
            serverRelativePath = fileUrl;
        }
        else
        {
            var cleanUrl = Uri.UnescapeDataString(fileUrl);
            try { var uri = new Uri(cleanUrl.StartsWith("http") ? cleanUrl : "http://dummy" + cleanUrl); serverRelativePath = uri.LocalPath; } catch { serverRelativePath = cleanUrl; }
        }
        var segments = serverRelativePath.Split(new[] { '/' }, StringSplitOptions.None);
        var safePath = string.Join("/", segments.Select(s => Uri.EscapeDataString(s)));
        var requestUrl = $"{apiRoot}/_api/web/GetFileByServerRelativeUrl('{safePath}')/$value";
        var resp = await _http.GetAsync(requestUrl, ct);
        if (!resp.IsSuccessStatusCode) throw new HttpRequestException($"Download Failed {resp.StatusCode}");
        return await resp.Content.ReadAsStreamAsync(ct);
    }

    private async Task EnsureSuccess(HttpResponseMessage r, string u) { if (!r.IsSuccessStatusCode) throw new HttpRequestException($"HTTP {r.StatusCode} for {u}"); }
}

// BasePermissions.Low bit parsing, extracted so it can be unit-tested without a live SharePoint call.
public static class BasePermissionsParser
{
    private const ulong ViewListItems = 1; // BasePermissions Low bit 0

    public static bool CanViewListItems(string? low)
    {
        if (string.IsNullOrEmpty(low) || !ulong.TryParse(low, out var lowValue)) return false;
        return (lowValue & ViewListItems) == ViewListItems;
    }
}

public sealed class SharePointService
{
    private readonly SharePointClient _client;
    private readonly ILogger<SharePointService> _log;
    private readonly IOptions<SharePointOptions> _opt;
    public SharePointService(SharePointClient c, ILogger<SharePointService> l, IOptions<SharePointOptions> opt) { _client = c; _log = l; _opt = opt; }
    public async Task<string> GetCurrentUserAsync(CancellationToken ct) => "User Check OK";

    // Stage 5 permission gate: GETs SharePoint's GetUserEffectivePermissions for a given file + SharePoint login
    // name, parses BasePermissions.Low, and returns true only if ViewListItems (bit 0, value 1) is set.
    // Builds the GetUserEffectivePermissions REST URL. The file path is inserted literally inside the
    // single-quoted OData literal (only "'" is escaped to "''", SharePoint's own literal-escaping
    // convention) — it must NOT be URL-encoded, or GetFileByServerRelativeUrl fails to resolve paths
    // containing spaces or other characters SharePoint expects verbatim. Only the @u login value,
    // which is a query-string value, is passed through Uri.EscapeDataString.
    public static string BuildUserEffectivePermissionsUrl(string secureSiteUrl, string fileServerRelativeUrl, string spLoginName)
    {
        var secureSite = secureSiteUrl.TrimEnd('/');
        var literalPath = fileServerRelativeUrl.Replace("'", "''");
        var loginEncoded = Uri.EscapeDataString(spLoginName);
        return $"{secureSite}/_api/web/GetFileByServerRelativeUrl('{literalPath}')/ListItemAllFields/GetUserEffectivePermissions(@u)?@u='{loginEncoded}'";
    }

    // Preserved for sp_reveal_original: permission check against the secure (unmasked) site,
    // where the revealed original document actually lives.
    public Task<bool> UserCanReadAsync(string fileServerRelativeUrl, string spLoginName, CancellationToken ct)
        => UserCanReadAsync(fileServerRelativeUrl, spLoginName, _opt.Value.SecureSiteUrl, ct);

    // Retrieval trimming must check permissions against whichever site the candidate document was
    // actually indexed/retrieved from (the masked site for sp_retrieve/debug-retrieve candidates),
    // never silently substituting the secure site's permissions -- masked and secure libraries may
    // intentionally carry different grants. Fails closed (returns false) on any error, timeout,
    // missing document, or unrecognized response shape.
    public async Task<bool> UserCanReadAsync(string fileServerRelativeUrl, string spLoginName, string siteBaseUrl, CancellationToken ct)
    {
        try
        {
            var url = BuildUserEffectivePermissionsUrl(siteBaseUrl, fileServerRelativeUrl, spLoginName);

            var doc = await _client.GetAsync(url, ct);
            if (!JsonHelpers.TryPath(doc.RootElement, "d.GetUserEffectivePermissions.Low", out var lowEl))
                if (!JsonHelpers.TryPath(doc.RootElement, "GetUserEffectivePermissions.Low", out lowEl))
                    return false;

            var low = lowEl.ValueKind == JsonValueKind.String ? lowEl.GetString() : lowEl.ToString();
            return BasePermissionsParser.CanViewListItems(low);
        }
        catch (Exception ex)
        {
            _log.LogWarning($"[PERM CHECK FAILED] {ex.Message}");
            return false;
        }
    }

    public async Task<IReadOnlyList<SpFileInfo>> SearchFilesAsync(string kql, int top, CancellationToken ct)
    {
        try
        {
            var url = $"_api/search/query?querytext='{Uri.EscapeDataString(kql)}'&rowlimit={top}&selectproperties='Title,Path,ServerRelativeUrl'";
            var doc = await _client.GetAsync(url, ct);
            return ParseResults(doc);
        }
        catch (Exception ex)
        {
            _log.LogWarning($"GET Search failed ({ex.Message}). Switching to POST.");
            try
            {
                // CORRECT JSON ARRAY FORMAT
                var payload = new { request = new { Querytext = kql, RowLimit = top, SelectProperties = new[] { "Title", "Path", "ServerRelativeUrl" } } };
                var doc = await _client.PostQueryAsync(payload, ct);
                return ParseResults(doc);
            }
            catch (Exception postEx) { _log.LogError($"POST Search Failed: {postEx.Message}"); return new List<SpFileInfo>(); }
        }
    }

    public async Task<string> DownloadTextAsync(string url, string? siteUrl, CancellationToken ct, bool alreadyNormalized = false)
    {
        await using var s = await _client.GetFileAsync(url, siteUrl, ct, alreadyNormalized);
        using var ms = new MemoryStream();
        await s.CopyToAsync(ms, ct);
        return FileTextExtractor.ExtractText(url, ms.ToArray());
    }

    private List<SpFileInfo> ParseResults(JsonDocument doc)
    {
        var list = new List<SpFileInfo>();
        JsonElement rows;
        if (!JsonHelpers.TryPath(doc.RootElement, "d.query.PrimaryQueryResult.RelevantResults.Table.Rows.results", out rows))
            if (!JsonHelpers.TryPath(doc.RootElement, "d.postquery.PrimaryQueryResult.RelevantResults.Table.Rows.results", out rows))
                JsonHelpers.TryPath(doc.RootElement, "PrimaryQueryResult.RelevantResults.Table.Rows", out rows);

        if (rows.ValueKind == JsonValueKind.Array)
        {
            foreach (var r in rows.EnumerateArray())
            {
                string t = "", p = "", s = "";
                JsonElement cells;
                if (!JsonHelpers.TryPath(r, "Cells.results", out cells)) r.TryGetProperty("Cells", out cells);
                if (cells.ValueKind == JsonValueKind.Array)
                {
                    foreach (var c in cells.EnumerateArray())
                    {
                        var k = c.GetProperty("Key").GetString(); var v = c.GetProperty("Value").GetString();
                        if (k == "Title") t = v ?? ""; if (k == "Path") p = v ?? ""; if (k == "ServerRelativeUrl") s = v ?? "";
                    }
                    if (string.IsNullOrEmpty(s) && !string.IsNullOrEmpty(p)) { try { s = new Uri(p).LocalPath; } catch { s = p; } }
                    if (!string.IsNullOrEmpty(p)) list.Add(new SpFileInfo(t, p, s));
                }
            }
        }
        return list;
    }
}

public static class JsonHelpers { public static bool TryPath(JsonElement e, string p, out JsonElement r) { r = e; foreach (var s in p.Split('.')) if (r.ValueKind != JsonValueKind.Object || !r.TryGetProperty(s, out r)) return false; return true; } }
public sealed record SpFileInfo(string Title, string Path, string ServerRelativeUrl);

static class FileTextExtractor
{
    public static string ExtractText(string name, byte[] data)
    {
        var ext = Path.GetExtension(name).ToLowerInvariant();
        if (ext == ".docx") return ExtractDocx(data);
        if (ext == ".pdf") return ExtractPdf(data);
        return Encoding.UTF8.GetString(data);
    }
    private static string ExtractDocx(byte[] data)
    {
        try
        {
            using var doc = WordprocessingDocument.Open(new MemoryStream(data), false);
            var sb = new StringBuilder();
            if (doc.MainDocumentPart?.Document.Body != null) foreach (var p in doc.MainDocumentPart.Document.Body.Descendants<Paragraph>()) sb.AppendLine(p.InnerText);
            return sb.ToString();
        }
        catch { return "[DOCX ERROR]"; }
    }
    private static string ExtractPdf(byte[] data)
    {
        try
        {
            using var doc = PdfDocument.Open(data); var sb = new StringBuilder();
            foreach (var page in doc.GetPages())
            {
                var text = TryContentOrderExtractor(page) ?? LettersFallback(page);
                if (!string.IsNullOrWhiteSpace(text)) sb.AppendLine(text);
            }
            return sb.ToString();
        }
        catch { return "[PDF ERROR]"; }
    }
    private static string? TryContentOrderExtractor(Page page)
    {
        try
        {
            var type = Type.GetType("UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor.ContentOrderTextExtractor, UglyToad.PdfPig", false);
            if (type == null) return null;
            return type.GetMethod("GetText", new[] { typeof(Page) })?.Invoke(null, new object[] { page }) as string;
        }
        catch { return null; }
    }
    private static string LettersFallback(Page page)
    {
        var sb = new StringBuilder(); var letters = page.Letters; double? prevBottom = null, prevRight = null;
        double avgWidth = letters.Any() ? letters.Average(l => l.GlyphRectangle.Width) : 0.0;
        foreach (var l in letters)
        {
            if (prevBottom.HasValue && Math.Abs(l.GlyphRectangle.Bottom - prevBottom.Value) > (avgWidth * 1.5)) sb.AppendLine();
            else if (prevRight.HasValue) { var gap = l.GlyphRectangle.Left - prevRight.Value; if (gap > avgWidth * 0.6) sb.Append(' '); }
            sb.Append(l.Value); prevRight = l.GlyphRectangle.Right; prevBottom = l.GlyphRectangle.Bottom;
        }
        return sb.ToString();
    }
}

// ------------------------------------------------------------
// 7. BERT ENGINE CLASS
// ------------------------------------------------------------
public class BertEngine
{
    private readonly MLContext _mlContext;
    private readonly ITransformer _model;
    private readonly BertTokenizer _tokenizer;
    private readonly PredictionEngine<BertInput, BertOutput> _predictionEngine;
    private readonly object _lock = new object();
    private readonly int EmbeddingsSize;

    public BertEngine(string modelPath, string vocabPath, int embeddingDimension)
    {
        EmbeddingsSize = embeddingDimension;
        _mlContext = new MLContext();
        _tokenizer = CreateTokenizer(vocabPath);
        var pipeline = _mlContext.Transforms.ApplyOnnxModel(modelFile: modelPath, outputColumnNames: new[] { "last_hidden_state" }, inputColumnNames: new[] { "input_ids", "attention_mask" });
        var emptyData = _mlContext.Data.LoadFromEnumerable(new List<BertInput>());
        _model = pipeline.Fit(emptyData);
        _predictionEngine = _mlContext.Model.CreatePredictionEngine<BertInput, BertOutput>(_model);
    }

    // mBERT-cased: casing must be preserved (do not lowercase before tokenization).
    public static BertTokenizer CreateTokenizer(string vocabPath) =>
        BertTokenizer.Create(vocabPath, new BertOptions { LowerCaseBeforeTokenization = false });

    // EncodeToIds does not add special tokens; add [CLS]/[SEP] explicitly and
    // truncate the content to 510 tokens so the encoded sequence (with the two
    // special tokens) stays within the model's 512-token limit. Extracted as a
    // static method (taking the tokenizer, not the whole engine) so it is
    // testable without loading the ONNX model.
    public static long[] EncodeWithSpecialTokens(BertTokenizer tokenizer, string text)
    {
        var contentTokens = tokenizer.EncodeToIds(text);
        var contentCount = Math.Min(contentTokens.Count, 510);
        var count = contentCount + 2;
        var inputIds = new long[count];
        inputIds[0] = tokenizer.ClassificationTokenId;
        for (int i = 0; i < contentCount; i++) inputIds[i + 1] = contentTokens[i];
        inputIds[count - 1] = tokenizer.SeparatorTokenId;
        return inputIds;
    }

    public float[] GenerateEmbedding(string text)
    {
        var inputIds = EncodeWithSpecialTokens(_tokenizer, text);
        var count = inputIds.Length;
        var attentionMask = Enumerable.Repeat(1L, count).ToArray();
        var input = new BertInput { InputIds = inputIds, AttentionMask = attentionMask};
        BertOutput output;
        lock (_lock) { output = _predictionEngine.Predict(input); }
        return PerformMeanPooling(output.LastHiddenState, count);
    }

    private float[] PerformMeanPooling(float[] lastHiddenState, int tokenCount)
    {
        float[] averagedVector = new float[EmbeddingsSize];
        for (int i = 0; i < tokenCount; i++)
        {
            int offset = i * EmbeddingsSize;
            for (int j = 0; j < EmbeddingsSize; j++) averagedVector[j] += lastHiddenState[offset + j];
        }
        for (int j = 0; j < EmbeddingsSize; j++) averagedVector[j] /= tokenCount;
        return averagedVector;
    }
}

public class BertInput { [ColumnName("input_ids")] public long[] InputIds { get; set; } [ColumnName("attention_mask")] public long[] AttentionMask { get; set; } }
public class BertOutput { [ColumnName("last_hidden_state")] public float[] LastHiddenState { get; set; } }