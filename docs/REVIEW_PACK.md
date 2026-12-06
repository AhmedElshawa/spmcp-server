# Review Pack — per-user auth (feature/per-user-auth)

Source excerpts for audit review, extracted verbatim from `src/SPMCP.Server/Program.cs`
and `src/SPMCP.Indexer/IndexerWorker.cs` as they stand on `feature/per-user-auth`.

## 1. TokenValidationRules (full source)

```csharp
// Pure predicate extracted from OnTokenValidated so it can be unit-tested without a real JwtBearer pipeline.
public static class TokenValidationRules
{
    public static bool IsAcceptable(System.Security.Claims.ClaimsPrincipal? principal, out string failureReason)
    {
        var oid = principal?.FindFirst("oid")?.Value;
        var idtyp = principal?.FindFirst("idtyp")?.Value;
        var scp = principal?.FindFirst("scp")?.Value;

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
```

## 2. SecureLinkService (full source)

```csharp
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
```

## 3. /secure-view/{id} endpoint (full source, as it is now)

```csharp
app.MapGet($"/{securePathPrefix}/{{id}}", (string id, HttpContext http, SecureLinkService secureService, ILoggerFactory loggerFactory) =>
{
    var logger = loggerFactory.CreateLogger("SecureView");
    var oid = http.User.FindFirst("oid")?.Value;
    if (string.IsNullOrEmpty(oid) || !secureService.TryRetrieve(id, oid, out var data))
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
                        ACCESS ID: {Guid.NewGuid()} &bull; AUDIT LOGGED
                    </p>
                </div>
            </body>
        </html>";

    return Results.Content(html, "text/html; charset=utf-8");

}).RequireAuthorization();
```

## 4. ConfigLoginNameMapper (full source)

```csharp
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
```

## 5. SharePointService.UserCanReadAsync (full source)

```csharp
// Stage 5 permission gate: GETs SharePoint's GetUserEffectivePermissions for a given file + SharePoint login
// name, parses BasePermissions.Low, and returns true only if ViewListItems (bit 0, value 1) is set.
public async Task<bool> UserCanReadAsync(string fileServerRelativeUrl, string spLoginName, CancellationToken ct)
{
    try
    {
        var secureSite = _opt.Value.SecureSiteUrl.TrimEnd('/');
        var segments = fileServerRelativeUrl.Split('/');
        var safePath = string.Join("/", segments.Select(s => Uri.EscapeDataString(s)));
        var loginEncoded = Uri.EscapeDataString(spLoginName);
        var url = $"{secureSite}/_api/web/GetFileByServerRelativeUrl('{safePath}')/ListItemAllFields/GetUserEffectivePermissions(@u)?@u='{loginEncoded}'";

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
```

## 6. BasePermissionsParser (full source)

```csharp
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
```

## 7. RevealOriginalAsync (full source, as it is now)

```csharp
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

        // 4. Store the (Potentially Shortened) Data, bound to the calling user and single-use.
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
```

## 8. OnTokenValidated handler and McpUser policy registration

```csharp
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
});
```

## 9. MapMcp line

```csharp
// MCP endpoint: now requires a validated delegated user token (see "McpUser" policy above).
app.MapMcp("/mcp/stream").RequireAuthorization("McpUser");
```
