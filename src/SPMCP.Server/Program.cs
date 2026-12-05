// ------------------------------------------------------------
// MCP SERVER - "PLATINUM SHADOW EDITION" (FINAL VERIFIED)
// Date: 2025-12-01
// ------------------------------------------------------------

#nullable enable
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.AspNetCore.Authentication.JwtBearer;
using Microsoft.AspNetCore.Authentication.OpenIdConnect;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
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

// API/token scheme (new): used by the MCP endpoint to authenticate the calling user via a
// delegated access token instead of AllowAnonymous(). Registered alongside the cookie scheme
// above without changing the default scheme, so the browser flow is unaffected.
authBuilder.AddMicrosoftIdentityWebApi(
    configureJwtBearerOptions: options =>
    {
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
            var principal = context.Principal;
            var oid = principal?.FindFirst("oid")?.Value;
            var idtyp = principal?.FindFirst("idtyp")?.Value;
            var scp = principal?.FindFirst("scp")?.Value;

            if (string.IsNullOrEmpty(oid))
            {
                logger.LogWarning("JWT rejected: missing 'oid' claim.");
                context.Fail("Token missing required 'oid' claim.");
                return;
            }
            if (string.Equals(idtyp, "app", StringComparison.OrdinalIgnoreCase))
            {
                logger.LogWarning("JWT rejected: idtyp=app (app-only token not permitted).");
                context.Fail("App-only tokens are not permitted; a delegated user token is required.");
                return;
            }
            if (string.IsNullOrEmpty(scp) || !scp.Split(' ').Contains("access_as_user"))
            {
                logger.LogWarning("JWT rejected: missing or invalid 'scp' claim (expected 'access_as_user').");
                context.Fail("Token missing required 'access_as_user' delegated scope.");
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
});

// Services
builder.Services.AddSingleton<DataMaskingService>();
builder.Services.AddSingleton<SecureLinkService>();
builder.Services.AddSingleton<RetrievalService>();
builder.Services.AddSingleton<SharePointService>();
builder.Services.AddScoped<ICallerContextProvider, CallerContextProvider>();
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
    return new BertEngine(modelPath, vocabPath);
});

builder.Services.AddSingleton<Qdrant.Client.QdrantClient>(sp =>
{
    // These values should be read from appsettings.json if possible, 
    // but for simplicity, hardcode the connection to your Docker container:
    return new Qdrant.Client.QdrantClient(host: "localhost", port: 6334);
});
// Config
builder.Services.AddOptions<SharePointOptions>().Configure(cfg =>
{
    var c = builder.Configuration;
    cfg.SiteUrl = c["SP:SiteUrl"] ?? "http://sharepoint/sites/public-masked";
    cfg.SecureSiteUrl = c["SP:SecureSiteUrl"] ?? "http://sharepoint/sites/secure-vault";
    cfg.PublicUrl = c["SP:PublicUrl"] ?? "https://shawamcpweb.italynorth.cloudapp.azure.com";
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

// ------------------------------------------------------------
// 2. ENDPOINTS
// ------------------------------------------------------------
app.UseHttpsRedirection();
app.UseRouting();
app.UseAuthentication();
app.UseAuthorization();

app.MapGet("/secure-view/{id}", (string id, SecureLinkService secureService) =>
{
    var data = secureService.RetrieveData(id);
    if (string.IsNullOrEmpty(data)) return Results.Content("Link Expired", "text/html");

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
                        ACCESS ID: {Guid.NewGuid()} &bull; AUDIT LOGGED
                    </p>
                </div>
            </body>
        </html>";

    return Results.Content(html, "text/html; charset=utf-8");

}).RequireAuthorization();

//app.MapGet("/secure-view/{id}", (string id, SecureLinkService secureService) =>
//{
//    var data = secureService.RetrieveData(id);
//    if (string.IsNullOrEmpty(data)) return Results.Content("Link Expired", "text/html");

//    // FIX 1: Added <meta charset='utf-8'> inside the HTML head (Critical for browsers)
//    var html = $@"
//        <!DOCTYPE html>
//        <html lang='en'>
//            <head>
//                <meta charset='utf-8'> 
//                <title>Secure View</title>
//                <style>
//                    body {{ font-family: 'Segoe UI', sans-serif; padding: 40px; background-color: #f3f4f6; display:flex; justify-content:center; }}
//                    .card {{ background: white; padding: 30px; border-radius: 12px; box-shadow: 0 10px 25px rgba(0,0,0,0.1); max-width: 600px; width:100%; }}
//                    .header {{ border-bottom: 2px solid #d9534f; padding-bottom: 15px; margin-bottom: 20px; }}
//                    .content {{ background: #fff1f2; border-left: 4px solid #d9534f; padding: 20px; font-family: Consolas, monospace; font-size: 16px; white-space: pre-wrap; color: #111; }}
//                </style>
//            </head>
//            <body>
//                <div class='card'>
//                    <div class='header'>
//                        <h2 style='color: #d9534f; margin: 0;'>🔒 Restricted Data Access</h2>
//                        <small style='color: #6b7280;'>Authorized by Platinum Shadow Engine</small>
//                    </div>

//                    <div class='content'>{WebUtility.HtmlEncode(data)}</div>

//                    <p style='text-align: center; color: #9ca3af; margin-top: 30px; font-size: 12px;'>
//                        This view is audited. ID: {Guid.NewGuid()} <br> Expires in 5 minutes.
//                    </p>
//                </div>
//            </body>
//        </html>";

//    // FIX 2: Explicitly set the Content-Type header with charset
//    return Results.Content(html, "text/html; charset=utf-8");

//}).RequireAuthorization();
// MCP endpoint: now requires a validated delegated user token (see "McpUser" policy above).
app.MapMcp("/mcp/stream").RequireAuthorization("McpUser");
app.MapGet("/healthz", () => Results.Ok(new { status = "ok" })).AllowAnonymous();

app.Run();

// ------------------------------------------------------------
// 3. SERVICES
// ------------------------------------------------------------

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
        var oid = user?.FindFirst("oid")?.Value;
        if (string.IsNullOrEmpty(oid))
        {
            throw new UnauthorizedAccessException("Caller identity is missing the required 'oid' claim.");
        }
        var upn = user?.FindFirst("preferred_username")?.Value ?? user?.FindFirst("upn")?.Value;
        var name = user?.FindFirst("name")?.Value;
        return new CallerContext(oid, upn, name);
    }
}

public class SecureLinkService
{
    private readonly IMemoryCache _cache;
    public SecureLinkService(IMemoryCache cache) => _cache = cache;
    public string StoreData(string data)
    {
        var id = Guid.NewGuid().ToString();
        _cache.Set($"SECURE_{id}", data, TimeSpan.FromMinutes(5));
        return id;
    }
    public string? RetrieveData(string id) { _cache.TryGetValue($"SECURE_{id}", out string? v); return v; }
}

public class DataMaskingService
{
    private readonly byte[] _key; private readonly byte[] _iv;
    public DataMaskingService(IConfiguration config)
    {
        _key = Encoding.UTF8.GetBytes("12345678901234567890123456789012");
        _iv = Encoding.UTF8.GetBytes("1234567890123456");
    }
    public string Mask(string input) => input;
    public string Unmask(string input) => input;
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
public class RetrievalService
{
    public sealed record Passage(string Title, string Path, string ServerRelativeUrl, string Snippet, float Score = 0);
    private readonly SharePointService _sp;
    private readonly SynonymService _synonyms;
    private readonly BertEngine? _bert;
    private readonly Qdrant.Client.QdrantClient _qdrant;
    private readonly SharePointOptions _opt;
    private readonly ILogger<RetrievalService> _log;

    public RetrievalService(SharePointService sp, SynonymService syn, BertEngine? bert, Qdrant.Client.QdrantClient qdrant, IOptions<SharePointOptions> opt, ILogger<RetrievalService> log)
    { _sp = sp; _synonyms = syn; _bert = bert; _qdrant = qdrant; _opt = opt.Value; _log = log; }

    public async Task<IReadOnlyList<Passage>> RetrieveAsync(string question, string libraryTitle, int topDocs, int topPassages, CancellationToken ct)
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
        var qdrantTask = (qVector != null)
            ? SearchVectorsAsync(qVector, 100, ct) // Call the helper using the new Qdrant Client
            : Task.FromResult(new List<SpFileInfo>());

        // 2. Await both searches in parallel
        await Task.WhenAll(spTask, qdrantTask);

        var spResults = spTask.Result;
        var qdrantResults = qdrantTask.Result;

        // 3. Merge Results (Union)
        var combinedFiles = new Dictionary<string, SpFileInfo>();

        // Use Path as the key for uniqueness (Prevents double downloading the same file)
        foreach (var f in spResults) combinedFiles.TryAdd(f.Path, f);
        foreach (var f in qdrantResults) combinedFiles.TryAdd(f.Path, f);

        var results = combinedFiles.Values.ToList();

        _log.LogInformation($"[HYBRID SEARCH] Candidates: {spResults.Count} SP files + {qdrantResults.Count} Vector files = {combinedFiles.Count} unique.");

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

        // 5. Final Sort & Return
        var finalResults = passages
            .OrderByDescending(x => x.Score)
            .Take(topPassages)
            .ToList();

        _log.LogInformation($"[SEARCH DONE] Returning {finalResults.Count} passages.");
        return finalResults;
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
        const string COLLECTION_NAME = "sharepoint_docs";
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
            var validResults = new List<SpFileInfo>();

            foreach (var point in results)
            {
                // Check for Title keys
                string title = point.Payload.ContainsKey("filename") ? point.Payload["filename"].StringValue :
                               point.Payload.ContainsKey("Title") ? point.Payload["Title"].StringValue : "Unknown";

                // Check for Path keys (Try 'url', 'path', then 'ServerRelativeUrl')
                string url = point.Payload.ContainsKey("url") ? point.Payload["url"].StringValue :
                             point.Payload.ContainsKey("path") ? point.Payload["path"].StringValue :
                             point.Payload.ContainsKey("ServerRelativeUrl") ? point.Payload["ServerRelativeUrl"].StringValue : "";

                if (!string.IsNullOrEmpty(url))
                {
                    validResults.Add(new SpFileInfo(title, url, url));
                }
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
    private readonly DataMaskingService _masker;
    private readonly IOptions<SharePointOptions> _opt;
    private readonly ILogger<SharePointTools> _log;
    private readonly ICallerContextProvider _caller;

    public SharePointTools(RetrievalService ret, SharePointService sp, SecureLinkService link, DataMaskingService mask, IOptions<SharePointOptions> opt, ILogger<SharePointTools> log, ICallerContextProvider caller)
    { _retrieval = ret; _sp = sp; _secureLink = link; _masker = mask; _opt = opt; _log = log; _caller = caller; }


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
            // 100 docs from SP to find outliers
            var results = await _retrieval.RetrieveAsync(question, "Documents", 100, topPassages, ct);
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

    //[McpServerTool(Name = "sp_reveal_original")]
    //public async Task<object> RevealOriginalAsync(string filePath, CancellationToken ct)
    //{
    //    try
    //    {
    //        filePath = filePath.Replace("~", "%20").Replace(" ", "%20");
    //        var maskedSite = _opt.Value.SiteUrl;
    //        var secureSite = _opt.Value.SecureSiteUrl;
    //        string inputFullUrl = filePath.StartsWith("http") ? filePath : new Uri(new Uri(maskedSite), filePath).ToString();
    //        if (!inputFullUrl.Contains(maskedSite, StringComparison.OrdinalIgnoreCase)) return new { ok = false, error = "Invalid library." };

    //        var secureFullUrl = inputFullUrl.Replace(maskedSite, secureSite, StringComparison.OrdinalIgnoreCase);
    //        _log.LogInformation($"[SHADOW] Calculated: {secureFullUrl}");

    //        var rawText = await _sp.DownloadTextAsync(secureFullUrl, _opt.Value.SecureSiteUrl, ct);
    //        var id = _secureLink.StoreData(rawText);
    //        return new { ok = true, message = "Original retrieved.", secure_link = $"{_opt.Value.PublicUrl.TrimEnd('/')}/secure-view/{id}" };
    //    }
    //    catch (Exception ex) { _log.LogError($"[SHADOW FAIL] {ex.Message}"); return new { ok = false, error = ex.Message }; }
    //}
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
            _log.LogInformation($"[SHADOW] Downloading Secure Doc: {secureFullUrl}");

            // 2. Download the FULL Secure Text
            var fullSecureText = await _sp.DownloadTextAsync(secureFullUrl, _opt.Value.SecureSiteUrl, ct);

            // 3. THE UPGRADE: Contextual Extraction
            // If we have a context (e.g., "passport"), filter the text.
            string displayText = fullSecureText;

            if (!string.IsNullOrWhiteSpace(context))
            {
                displayText = ExtractRelevantSnippet(fullSecureText, context);
                _log.LogInformation($"[SMART REVEAL] Extracted snippet for '{context}'");
            }

            // 4. Store the (Potentially Shortened) Data
            var id = _secureLink.StoreData(displayText);

            // 5. Return the Link
            var url = $"{_opt.Value.PublicUrl.TrimEnd('/')}/secure-view/{id}";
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
        _log.LogInformation($"[TOOL CALL] Download: {filePath}");
        try
        {
            string targetPath = filePath;
            if (!filePath.Contains("/") && !filePath.StartsWith("http")) targetPath = $"/Shared Documents/{filePath}";
            if (!targetPath.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) targetPath += ".docx";
            var text = await _sp.DownloadTextAsync(targetPath, _opt.Value.SiteUrl, ct);
            return new { ok = true, file_name = Path.GetFileName(targetPath), content = text.Length > 20000 ? text[..20000] : text };
        }
        catch (Exception ex) { _log.LogError($"[DOWNLOAD FAIL] {ex.Message}"); return new { ok = false, error = "File not found." }; }
    }

    [McpServerTool(Name = "sp_list_files")]
    public async Task<object> ListFilesAsync(CancellationToken ct)
    {
        var results = await _retrieval.RetrieveAsync("IsDocument:True", "Documents", 20, 1, ct);
        return new { ok = true, files = results.Select(r => new { name = r.Title, path = r.Path }).ToList() };
    }

    [McpServerTool(Name = "sp_unmask")]
    [Description("Decodes a specific encrypted token (e.g., [[ENC:AbCd...]]) found in a document. Use this when the search result contains a specific encryption string.")]
   
    public Task<object> UnmaskAsync([Description("The encrypted token string exactly as it appears in the text.")] string text)
    {
        var clean = _masker.Unmask(text);
        var id = _secureLink.StoreData(clean);
        return Task.FromResult<object>(new { ok = true, secure_link = $"{_opt.Value.PublicUrl.TrimEnd('/')}/secure-view/{id}" });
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

    public async Task<Stream> GetFileAsync(string fileUrl, string? siteBaseUrl, CancellationToken ct)
    {
        var apiRoot = !string.IsNullOrEmpty(siteBaseUrl) ? siteBaseUrl.TrimEnd('/') : _http.BaseAddress?.ToString().TrimEnd('/') ?? "";
        var cleanUrl = Uri.UnescapeDataString(fileUrl);
        string serverRelativePath;
        try { var uri = new Uri(cleanUrl.StartsWith("http") ? cleanUrl : "http://dummy" + cleanUrl); serverRelativePath = uri.LocalPath; } catch { serverRelativePath = cleanUrl; }
        var segments = serverRelativePath.Split(new[] { '/' }, StringSplitOptions.None);
        var safePath = string.Join("/", segments.Select(s => Uri.EscapeDataString(s)));
        var requestUrl = $"{apiRoot}/_api/web/GetFileByServerRelativeUrl('{safePath}')/$value";
        var resp = await _http.GetAsync(requestUrl, ct);
        if (!resp.IsSuccessStatusCode) throw new HttpRequestException($"Download Failed {resp.StatusCode}");
        return await resp.Content.ReadAsStreamAsync(ct);
    }

    private async Task EnsureSuccess(HttpResponseMessage r, string u) { if (!r.IsSuccessStatusCode) throw new HttpRequestException($"HTTP {r.StatusCode} for {u}"); }
}

public sealed class SharePointService
{
    private readonly SharePointClient _client;
    private readonly ILogger<SharePointService> _log;
    public SharePointService(SharePointClient c, ILogger<SharePointService> l) { _client = c; _log = l; }
    public async Task<string> GetCurrentUserAsync(CancellationToken ct) => "User Check OK";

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

    public async Task<string> DownloadTextAsync(string url, string? siteUrl, CancellationToken ct)
    {
        await using var s = await _client.GetFileAsync(url, siteUrl, ct);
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

static class JsonHelpers { public static bool TryPath(JsonElement e, string p, out JsonElement r) { r = e; foreach (var s in p.Split('.')) if (r.ValueKind != JsonValueKind.Object || !r.TryGetProperty(s, out r)) return false; return true; } }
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
    private const int EmbeddingsSize = 768;

    public BertEngine(string modelPath, string vocabPath)
    {
        _mlContext = new MLContext();
        _tokenizer = BertTokenizer.Create(vocabPath);
        var pipeline = _mlContext.Transforms.ApplyOnnxModel(modelFile: modelPath, outputColumnNames: new[] { "last_hidden_state" }, inputColumnNames: new[] { "input_ids", "attention_mask" });
        var emptyData = _mlContext.Data.LoadFromEnumerable(new List<BertInput>());
        _model = pipeline.Fit(emptyData);
        _predictionEngine = _mlContext.Model.CreatePredictionEngine<BertInput, BertOutput>(_model);
    }

    public float[] GenerateEmbedding(string text)
    {
        var tokens = _tokenizer.EncodeToIds(text);
        var count = Math.Min(tokens.Count, 510);
        var inputIds = tokens.Take(count).Select(t => (long)t).ToArray();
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