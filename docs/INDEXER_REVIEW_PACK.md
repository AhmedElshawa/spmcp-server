# Indexer Review Pack

Read-only review artifact. No source code was modified to produce this document.

## 1. Full source

### src/SPMCP.Indexer/Program.cs

```csharp
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using SPMCP.Indexer;
using System.Net;

var builder = Host.CreateApplicationBuilder(args);

// 1. Config Services
builder.Services.AddOptions<SharePointOptions>().Configure(cfg => {
    var c = builder.Configuration;
    cfg.SiteUrl = c["SP:SiteUrl"];
    cfg.SecureSiteUrl = c["SP:SecureSiteUrl"] ?? "";
    cfg.Domain = c["SP:Domain"];
    cfg.Username = c["SP:Username"];
    cfg.Password = c["SP:Password"];
});

// 2. HTTP Client (Auth)
builder.Services.AddHttpClient<SharePointClient>((sp, http) => {
    var opt = sp.GetRequiredService<IOptions<SharePointOptions>>().Value;
    http.BaseAddress = new Uri(opt.SiteUrl.TrimEnd('/') + "/");
    http.DefaultRequestHeaders.TryAddWithoutValidation("Accept", "application/json;odata=verbose");
})
.ConfigurePrimaryHttpMessageHandler(sp => {
    var opt = sp.GetRequiredService<IOptions<SharePointOptions>>().Value;
    return new SocketsHttpHandler
    {
        Credentials = new NetworkCredential(opt.Username, opt.Password, opt.Domain)
    };
});

// 3. Core Services
builder.Services.AddSingleton<SharePointService>();
builder.Services.AddSingleton<BertEngine>(sp => {
    var modelPath = Path.Combine(AppContext.BaseDirectory, "model.onnx");
    var vocabPath = Path.Combine(AppContext.BaseDirectory, "vocab.txt");
    if (!File.Exists(modelPath)) throw new FileNotFoundException("Missing model.onnx");
    return new BertEngine(modelPath, vocabPath);
});

// 4. The Worker
builder.Services.AddHostedService<IndexerWorker>();

var host = builder.Build();
host.Run();



public sealed class SharePointOptions
{
    // These match the structure in appsettings.json
    public string SiteUrl { get; set; } = "";
    public string SecureSiteUrl { get; set; } = "";
    public string? PublicUrl { get; set; }
    public string? Domain { get; set; }
    public string? Username { get; set; }
    public string? Password { get; set; }
    public string DefaultLibraryTitle { get; set; } = "Documents";
}
```

### src/SPMCP.Indexer/IndexerWorker.cs

```csharp
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using Qdrant.Client;
using Qdrant.Client.Grpc;
using SPMCP.Indexer;
using System.Text;

public class IndexerWorker : BackgroundService
{
    private readonly SharePointService _sp;
    private readonly BertEngine _bert;
    private readonly ILogger<IndexerWorker> _log;
    private readonly QdrantClient _qdrant;
    private readonly string _libraryName;
    private readonly SharePointOptions _opt;
    private readonly IHostApplicationLifetime _lifetime;
    private const string COLLECTION = "sharepoint_docs";

    public IndexerWorker(SharePointService sp, BertEngine bert, IConfiguration config, IOptions<SharePointOptions> opt, IHostApplicationLifetime lifetime, ILogger<IndexerWorker> log)
    {
        _sp = sp;
        _bert = bert;
        _log = log;
        _opt = opt.Value;
        _lifetime = lifetime;
        _libraryName = config["SP:LibraryName"] ?? "Documents";

        var qHost = config["Qdrant:Host"] ?? "localhost";
        var qPort = int.Parse(config["Qdrant:Port"] ?? "6334");
        _qdrant = new QdrantClient(host: qHost, port: qPort);
    }

    // Stage 6 safety guard: refuse to start if the crawl root overlaps the secured (never-to-be-indexed) site.
    // Static + pure so it is unit-testable without constructing the whole worker (which needs a live BertEngine).
    public static bool CrawlRootOverlapsSecureSite(string? siteUrl, string? secureSiteUrl)
    {
        var site = siteUrl?.TrimEnd('/') ?? "";
        var secure = secureSiteUrl?.TrimEnd('/') ?? "";
        if (string.IsNullOrEmpty(secure)) return false;

        var siteRoot = site + "/";
        var secureRoot = secure + "/";
        return siteRoot.StartsWith(secureRoot, StringComparison.OrdinalIgnoreCase)
            || secureRoot.StartsWith(siteRoot, StringComparison.OrdinalIgnoreCase);
    }

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        if (CrawlRootOverlapsSecureSite(_opt.SiteUrl, _opt.SecureSiteUrl))
        {
            _log.LogCritical("Indexer refuses to start: SiteUrl overlaps SecureSiteUrl");
            _lifetime.StopApplication();
            return;
        }
        _log.LogInformation("Crawl root: {SiteUrl}; excluded: {SecureSiteUrl}", _opt.SiteUrl, _opt.SecureSiteUrl);

        _log.LogInformation("🚀 Indexer Service Started.");

        // 1. Create Qdrant Collection if missing
        await InitDatabase();

        while (!stoppingToken.IsCancellationRequested)
        {
            try
            {
                _log.LogInformation("🔄 Starting Sync Cycle...");

                // 2. Get Files from SharePoint
                var files = await _sp.GetAllDocumentsAsync(_libraryName, stoppingToken);
                _log.LogInformation($"📂 Found {files.Count} files in library.");

                foreach (var file in files)
                {
                    if (stoppingToken.IsCancellationRequested) break;

                    try
                    {
                        _log.LogInformation($"📄 Processing: {file.Title}");

                        // 3. Download Content
                        var text = await _sp.DownloadTextAsync(file.ServerRelativeUrl, null, stoppingToken);
                        if (string.IsNullOrWhiteSpace(text)) continue;

                        var points = new List<PointStruct>();
                        int chunkId = 0;

                        // 4. Chunk & Embed (Same logic as MCP)
                        foreach (var chunk in Chunk(text, 1000)) // 1000 chars per chunk
                        {
                            var vector = _bert.GenerateEmbedding(chunk);

                            // Create Unique ID for this chunk
                            var idStr = $"{file.ServerRelativeUrl}_{chunkId}";
                            var pointId = (ulong)idStr.GetHashCode(); // Simple Hash ID

                            // 5. Save to Qdrant
                            var point = new PointStruct
                            {
                                Id = pointId,
                                Vectors = vector,
                                Payload = {
                                    ["filename"] = file.Title,
                                    ["url"] = file.ServerRelativeUrl,
                                    ["content"] = chunk
                                }
                            };
                            points.Add(point);
                            chunkId++;
                        }

                        if (points.Any())
                        {
                            await _qdrant.UpsertAsync(COLLECTION, points, cancellationToken: stoppingToken);
                            _log.LogInformation($"   ✅ Indexed {points.Count} chunks.");
                        }
                    }
                    catch (Exception ex) { _log.LogError($"   ❌ Failed: {ex.Message}"); }
                }

                _log.LogInformation("💤 Cycle complete. Sleeping for 1 hour.");
            }
            catch (Exception ex)
            {
                _log.LogError($"🔥 Critical Indexer Error: {ex.Message}");
            }

            await Task.Delay(TimeSpan.FromHours(1), stoppingToken);
        }
    }

    private async Task InitDatabase()
    {
        try
        {
            var collections = await _qdrant.ListCollectionsAsync();
            if (!collections.Contains(COLLECTION))
            {
                _log.LogInformation($"Creating collection '{COLLECTION}'...");
                await _qdrant.CreateCollectionAsync(COLLECTION, new VectorParams { Size = 768, Distance = Distance.Cosine });
            }
        }
        catch (Exception ex) { _log.LogError($"Qdrant Init Failed: {ex.Message}"); }
    }

    private IEnumerable<string> Chunk(string text, int maxChars)
    {
        if (string.IsNullOrWhiteSpace(text)) yield break;
        // Structure-Aware Chunking (Same as MCP)
        var sections = text.Replace("\r", "").Split(new[] { "\n## " }, StringSplitOptions.RemoveEmptyEntries);
        foreach (var rawSec in sections)
        {
            string sec = rawSec.StartsWith("##") ? rawSec : "## " + rawSec;
            if (sec.Length <= maxChars) { yield return sec.Trim(); continue; }
            int start = 0;
            while (start < sec.Length)
            {
                int length = Math.Min(maxChars, sec.Length - start);
                yield return sec.Substring(start, length).Trim();
                if (start + length >= sec.Length) break;
                start = Math.Max(start + length - 200, start + 1);
            }
        }
    }
}
```

### src/SPMCP.Indexer/BertEngine.cs

```csharp
using Microsoft.ML;
using Microsoft.ML.Data;
using Microsoft.ML.Tokenizers;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace SPMCP.Indexer
{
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
         //   var tokenTypeIds = new long[count];
            var input = new BertInput { InputIds = inputIds, AttentionMask = attentionMask };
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

    public class BertInput { [ColumnName("input_ids")] public long[] InputIds { get; set; } [ColumnName("attention_mask")] public long[] AttentionMask { get; set; }  }
    public class BertOutput { [ColumnName("last_hidden_state")] public float[] LastHiddenState { get; set; } }
}
```

### src/SPMCP.Indexer/FileTextExtractor.cs

```csharp
using DocumentFormat.OpenXml.Packaging;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using UglyToad.PdfPig;
using DocumentFormat.OpenXml.Wordprocessing;
using UglyToad.PdfPig.Content;

namespace SPMCP.Indexer
{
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

}
```

### src/SPMCP.Indexer/SharePointClient.cs

```csharp
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace SPMCP.Indexer
{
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

}
```

### src/SPMCP.Indexer/SharePointService.cs

```csharp
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;

namespace SPMCP.Indexer
{
    public sealed class SharePointService
    {
        private readonly SharePointClient _client;
        private readonly ILogger<SharePointService> _log;
        public SharePointService(SharePointClient c, ILogger<SharePointService> l) { _client = c; _log = l; }

        // Add this record definition at the bottom of the file
        public sealed record SpFileInfo(string Title, string Path, string ServerRelativeUrl);
        public async Task<string> GetCurrentUserAsync(CancellationToken ct) => "User Check OK";

        // Add this to SharePointService class
        public async Task<List<SpFileInfo>> GetAllDocumentsAsync(string libraryTitle, CancellationToken ct)
        {
            // Simple CAML query to get all items
            var url = $"_api/web/lists/getbytitle('{libraryTitle}')/items?$select=FileLeafRef,FileRef,ServerRedirectedEmbedUri&$expand=File";
            var doc = await _client.GetAsync(url, ct);

            var list = new List<SpFileInfo>();
            var root = doc.RootElement;

            if (root.TryGetProperty("d", out var d) && d.TryGetProperty("results", out var results))
            {
                foreach (var item in results.EnumerateArray())
                {
                    try
                    {
                        var name = item.GetProperty("FileLeafRef").GetString() ?? "";
                        var path = item.GetProperty("FileRef").GetString() ?? "";
                        // Use path as ServerRelativeUrl
                        if (!string.IsNullOrEmpty(name)) list.Add(new SpFileInfo(name, path, path));
                    }
                    catch { }
                }
            }
            return list;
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

}
```

### src/SPMCP.Indexer/SPMCP.Indexer.csproj

```xml
<Project Sdk="Microsoft.NET.Sdk.Worker">

  <PropertyGroup>
    <TargetFramework>net8.0</TargetFramework>
    <Nullable>enable</Nullable>
    <ImplicitUsings>enable</ImplicitUsings>
    <UserSecretsId>dotnet-SPMCP.Indexer-80023e79-6993-4f6f-818b-9ff83c37b6ef</UserSecretsId>
  </PropertyGroup>

  <ItemGroup>
    <PackageReference Include="DocumentFormat.OpenXml" Version="3.3.0" />
    <PackageReference Include="Microsoft.Extensions.Hosting" Version="8.0.1" />
    <PackageReference Include="Microsoft.Extensions.Http" Version="10.0.0" />
    <PackageReference Include="Microsoft.ML" Version="5.0.0" />
    <PackageReference Include="Microsoft.ML.OnnxRuntime" Version="1.23.2" />
    <PackageReference Include="Microsoft.ML.OnnxTransformer" Version="5.0.0" />
    <PackageReference Include="Microsoft.ML.Tokenizers" Version="2.0.0" />
    <PackageReference Include="PdfPig" Version="0.1.13-alpha-20251124-ce563" />
    <PackageReference Include="Qdrant.Client" Version="1.16.1" />
  </ItemGroup>

  <ItemGroup>
    <None Update="model.onnx">
      <CopyToOutputDirectory>Always</CopyToOutputDirectory>
    </None>
    <None Update="vocab.txt">
      <CopyToOutputDirectory>Always</CopyToOutputDirectory>
    </None>
  </ItemGroup>
</Project>
```

### src/SPMCP.Indexer/appsettings.example.json

```json
{
  "Logging": {
    "LogLevel": {
      "Default": "Information",
      "Microsoft": "Warning"
    }
  },
  "SP": {
    "SiteUrl": "<sharepoint-site-url>",
    "SecureSiteUrl": "<sharepoint-secure-site-url>",
    "Domain": "<sharepoint-domain>",
    "Username": "<service-account-username>",
    "Password": "<service-account-password>",
    "LibraryName": "Documents"
  },
  "Qdrant": {
    "Host": "localhost",
    "Port": 6334
  }
}
```

### Server-side query embedding path (src/SPMCP.Server/Program.cs)

```csharp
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
```

```csharp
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
```

## 2. Facts I need stated explicitly

1. **Tokenizer**: `BertTokenizer.Create(vocabPath)` is called with no casing/truncation/special-token arguments in either engine (`src/SPMCP.Indexer/BertEngine.cs:24`, `src/SPMCP.Server/Program.cs:1300`), so lowercasing behavior comes entirely from the `Microsoft.ML.Tokenizers` 2.0.0 library default — **this cannot be confirmed from the checked-out application source alone** (the library implementation is outside this repo); it must be verified against the actual vocab file and/or the package's documented default. Truncation is a manual `Math.Min(tokens.Count, 510)` after encoding (`BertEngine.cs:34`, `Program.cs:1310`); `[CLS]`/`[SEP]` insertion is not visible in this code and is assumed to happen inside `EncodeToIds` (unconfirmed — would need to inspect the library). Out-of-vocab and Arabic-script handling are both delegated to `BertTokenizer`/the vocab file; no custom handling exists in either `BertEngine.cs`.
2. **Pooling**: manual mean pooling over the first `count` token positions (`BertEngine.cs:44-53`, `Program.cs:1320` equivalent), dividing by raw `tokenCount` rather than a separate attention-mask sum (they are equal here since every encoded token gets mask=1, no padding is used). No L2 normalization is applied anywhere after pooling, in either engine or before the Qdrant upsert (`grep` for `Normalize|L2|Sqrt` across both `BertEngine.cs` files found no hits outside the unrelated `CosineSimilarity` helper at `Program.cs:751`).
3. **Indexer vs. Server parity**: the tokenizer call (`BertTokenizer.Create(vocabPath)`), the 510-token truncation (`Math.Min(tokens.Count, 510)`), and the `PerformMeanPooling` body are textually identical between `src/SPMCP.Indexer/BertEngine.cs:24,34,44-54` and the `BertEngine` class in `src/SPMCP.Server/Program.cs:1300,1310,1320`. The structural difference is that the Indexer hardcodes `private const int EmbeddingsSize = 768` and a 2-argument constructor `BertEngine(string modelPath, string vocabPath)` (`BertEngine.cs:19,21`), while the Server's constructor takes `embeddingDimension` as an explicit parameter and stores it in a (non-const) field, sourced from `SpmcpServerOptions.EmbeddingDimension` (config key `Spmcp:EmbeddingDimension`, example value `768`, `Program.cs:1287-1296`). As long as that config value stays `768`, the two are byte-for-byte equivalent in output; if it is ever changed on the Server only, Server and Indexer vectors would become geometrically incompatible with no runtime error from the embedding code itself (Qdrant would reject an actual vector-size mismatch at upsert/search time against an existing collection, but a changed-and-redeployed Server pointed at a stale-dimension Qdrant collection would surface this as search failures, not silently wrong results).
4. **Chunking**: both the Indexer (`IndexerWorker.cs:89,146-163`) and the Server's `RetrievalService.RetrieveAsync` (`Program.cs`, `Chunk(text, 1000)` call inside the per-result loop) use the same character-based chunker: max 1000 chars per chunk, 200-char overlap (`start = Math.Max(start + length - 200, start + 1)`, `IndexerWorker.cs:161`), with "structure-aware" splitting on literal `"\n## "` markdown-style section markers before falling back to fixed-length slicing. No token count is used for chunk sizing (chars only). No document title/metadata is prepended to chunk text; `payload["filename"]` is stored as a separate Qdrant field, not concatenated into the chunk content (`IndexerWorker.cs:103-107`).
5. **Qdrant schema**: collection `"sharepoint_docs"` created with `VectorParams { Size = 768, Distance = Distance.Cosine }` (`IndexerWorker.cs:140`). Payload fields stored per point: `filename`, `url`, `content` (`IndexerWorker.cs:104-108`) — no chunk index, language, or permissions field is stored. Point ID is `(ulong)$"{file.ServerRelativeUrl}_{chunkId}".GetHashCode()` (`IndexerWorker.cs:95`) — a deterministic but **non-cryptographic 32-bit hash** cast to `ulong`, so it is reproducible across runs for the same URL+chunk-index pair (re-running upserts over the same IDs, it does not append duplicates) but is subject to `string.GetHashCode()` collisions (not guaranteed unique, and in .NET `GetHashCode()` is not guaranteed stable across process/runtime versions by the BCL contract, though in practice it is stable within a given runtime build).
6. **Deletions/updates**: there is no delete or diff logic anywhere in `IndexerWorker.cs` — a renamed or deleted SharePoint file is never removed from Qdrant (the old points simply stay forever, orphaned); a modified file is only updated if its chunk boundaries and count stay identical (same `chunkId` sequence re-hashes to the same point IDs and overwrites via `UpsertAsync`), but if the new content chunks differently (more/fewer/shifted chunks), old now-stale chunk points beyond the new chunk count are left behind rather than deleted.
7. **Crawl scope**: a single library per run, named by config key `SP:LibraryName` (default `"Documents"`, `IndexerWorker.cs:26`), queried via `_api/web/lists/getbytitle('{libraryTitle}')/items?$select=FileLeafRef,FileRef,ServerRedirectedEmbedUri&$expand=File` (`SharePointService.cs:24`, the `ServerRelativeUrl` used elsewhere is actually sourced from the `FileRef` field, not a dedicated `ServerRelativeUrl` select) — a single web/site only, no subsite recursion, and no file-extension or `FSObjType`/folder filter is applied in `GetAllDocumentsAsync` (all list items returned by the `$select` are added, which could include folder items, not just files). `SecureSiteUrl` exclusion (Stage 6) is enforced only as a **startup refusal-to-run guard** comparing `SiteUrl` vs `SecureSiteUrl` as URL prefixes (`IndexerWorker.cs:33-43,51-57`) — it is not a per-item runtime filter, so it only protects against crawling the secure site as the configured root/sub-path, not against e.g. a cross-site search result leaking in via `SearchFilesAsync`.
8. **Text extraction**: `.docx` via `DocumentFormat.OpenXml` (`FileTextExtractor.cs:21-30`, `ExtractDocx`) — only `Body.Descendants<Paragraph>().InnerText` is read; headers/footers are separate OpenXML parts and are **not** read, tables are not explicitly handled (though table cell paragraphs are still `Paragraph` descendants of the body and so are likely picked up), and comments are not read at all. `.pdf` via `UglyToad.PdfPig` (`FileTextExtractor.cs:32-45`), trying a reflection-located `ContentOrderTextExtractor` first (`TryContentOrderExtractor`, `FileTextExtractor.cs:47-55`) and falling back to a positional `LettersFallback` method (`FileTextExtractor.cs:57-67`) that spaces/line-breaks letters using glyph-rectangle gap heuristics. All other extensions fall through to `Encoding.UTF8.GetString(data)` (plain-text assumption; this would corrupt binary formats like `.xlsx`/`.pptx` despite being listed as supported formats in the task description — **no `.xlsx`/`.pptx` extraction code exists in this file**). On any exception, both `.docx` and `.pdf` extraction swallow it and return the literal string `"[DOCX ERROR]"` / `"[PDF ERROR]"` (`FileTextExtractor.cs:31,45`) with no logging, so extraction failures become an indexed, embedded, and searchable error-string chunk rather than a skipped file.
9. **Language handling**: no language detection, no per-language branching, and no Arabic normalization (alef/hamza/tatweel/diacritics) code exists anywhere in `BertEngine.cs`, `FileTextExtractor.cs`, `SharePointService.cs`, or `IndexerWorker.cs`. Any such normalization is possible, if at all, only inside the external `Microsoft.ML.Tokenizers` library's own vocab/tokenization, which is not part of this source review.
10. **Performance**: no explicit batch size — `BertEngine.GenerateEmbedding` is called once per chunk, serialized by `lock (_lock)` around `_predictionEngine.Predict` (`BertEngine.cs:39-40`), so there is no cross-chunk or cross-file parallelism in the Indexer's embedding step (contrast with the Server's `RetrievalService.RetrieveAsync`, which does run up to 4 concurrent file downloads via `SemaphoreSlim(maxConcurrency: 4)`, but that concurrency is not present in `IndexerWorker.ExecuteAsync`, whose `foreach (var file in files)` loop is sequential). No measured timings for a 181-chunk corpus were found in code comments or log format strings in any of the six Indexer files or in `MORNING_REPORT.md`.
11. **Failure handling**: per-file exceptions are caught and logged (`"   ❌ Failed: {ex.Message}"`, `IndexerWorker.cs:118`) without stopping the cycle — a single bad file does not fail the run, it is just skipped that cycle (no retry). A whole-cycle exception is also caught (`"🔥 Critical Indexer Error: {ex.Message}"`, `IndexerWorker.cs:123`) and the service still sleeps and retries the next hour (`Task.Delay(TimeSpan.FromHours(1))`, `IndexerWorker.cs:128`) rather than exiting — so a systemic failure (e.g., SharePoint auth broken) would silently retry forever, hourly, with only log output as a symptom. Re-running is idempotent for files whose content produces the same chunk count (same point IDs get overwritten by `UpsertAsync`), per the caveat in fact 6 above for files that re-chunk differently.
12. **Config keys read by the Indexer, with source**: `SP:SiteUrl`, `SP:SecureSiteUrl` (default `""`), `SP:Domain`, `SP:Username`, `SP:Password` (`Program.cs:13-17`, bound manually field-by-field, not `.Bind()`); `SP:LibraryName` (default `"Documents"`, `IndexerWorker.cs:26`); `Qdrant:Host` (default `"localhost"`) and `Qdrant:Port` (default `"6334"`, parsed with `int.Parse`) (`IndexerWorker.cs:28-29`). All of these are read through the standard `Host.CreateApplicationBuilder` configuration pipeline, so in practice any of `appsettings.json`, `appsettings.{Environment}.json`, user secrets (only active when `DOTNET_ENVIRONMENT`/`ASPNETCORE_ENVIRONMENT` = `Development`, enabled by the `<UserSecretsId>` in `SPMCP.Indexer.csproj`), environment variables (double-underscore syntax, e.g. `SP__SiteUrl`), or command-line arguments can supply them — the source review cannot determine which of these is actually used at deployment time, only that all are possible inputs. Two `SharePointOptions` properties, `PublicUrl` and `DefaultLibraryTitle` (`Program.cs:56,60`), are declared on the options class but are **never assigned** in the `Configure<SharePointOptions>` lambda (`Program.cs:13-17` only sets `SiteUrl`/`SecureSiteUrl`/`Domain`/`Username`/`Password`) — they always keep their C#-level defaults (`null` and `"Documents"` respectively) regardless of any config value, i.e. they are effectively dead configuration surface in the Indexer.

## 3. Known limitations already acknowledged in code comments or MORNING_REPORT.md

- `MORNING_REPORT.md` (Stage 6 section): "No code change was made to the Indexer's embedding, chunking, or crawl logic (per the global rules) — the guard only gates whether `ExecuteAsync`'s existing loop ever runs." — i.e. the `SecureSiteUrl` protection is explicitly documented as a startup-only gate, not a content-level filter.
- `MORNING_REPORT.md` ("Observed, not changed" section): `SharePointService.GetCurrentUserAsync` "still returns the literal string `\"User Check OK\"` rather than calling SharePoint — unrelated to this task's stages, not touched." (confirmed again in this review at `SharePointService.cs:18`).
- `MORNING_REPORT.md` (Stage 7 notes): `SecureLinkService`'s single-use cache entry hardcodes a 5-minute expiry directly against `IMemoryCache` with no injectable clock, and "expiry is intentionally not tested" — not an Indexer item, but documented as an acknowledged gap in the same report.
- In-code comments acknowledging shortcuts: `// Simple Hash ID` next to the `GetHashCode()`-based point ID (`IndexerWorker.cs:95`), and `// 1000 chars per chunk` / `// Same logic as MCP` (`IndexerWorker.cs:89,97`) — the author's own comments flag the ID scheme as a deliberately simple (not cryptographically robust) choice, and explicitly note the chunking is meant to mirror the Server's logic (confirmed true for the 1000/200-char parameters per fact 4 above).
- No comment or report text discusses: `.xlsx`/`.pptx` extraction (absent despite being implied as supported by the original project description), language/Arabic normalization, deletion/rename handling in Qdrant, or batch/parallelism limits — these appear to be unacknowledged gaps rather than documented, accepted limitations.

## Observed, not changed

- **No `.xlsx`/`.pptx` extraction path exists** in `FileTextExtractor.cs` despite the overall project description implying broader Office-format support; such files would silently fall through to raw `Encoding.UTF8.GetString(data)`, producing garbage/mojibake text that would still be chunked, embedded, and indexed as if it were valid content.
- **Indexer-vs-Server file-path escaping inconsistency**: `SharePointClient.cs` (Indexer) builds `GetFileByServerRelativeUrl('{safePath}')` using per-segment `Uri.EscapeDataString` (percent-encoding, e.g. spaces become `%20`), whereas the Server's `UserCanReadAsync`/download path (fixed in Stage 9) builds the same kind of URL using a literal `'`→`''` OData-string-escape with spaces left intact. These are two different URL-construction strategies for conceptually the same SharePoint REST call, in two different files of the same solution — not changed here per the read-only/no-fix instruction for this task, but worth reconciling in a future stage.
- **`SharePointOptions.PublicUrl` and `DefaultLibraryTitle` are declared but never bound from configuration** in `src/SPMCP.Indexer/Program.cs`'s `Configure<SharePointOptions>` lambda — dead configuration surface (see fact 12).
- **Qdrant point IDs use `string.GetHashCode()`** (`IndexerWorker.cs:95`), a 32-bit, non-cryptographic, collision-possible hash — a sufficiently large corpus could produce an accidental ID collision silently overwriting an unrelated chunk's vector/payload.
- **No deletion/rename handling in Qdrant** — orphaned points from deleted/renamed SharePoint files persist forever and would continue to surface in semantic search results.
- **Sequential, single-threaded embedding** in the Indexer (serialized by `lock (_lock)` with no batching) — a potential throughput bottleneck for large libraries, with no configurable concurrency knob.
- **Tokenizer casing/special-token behavior cannot be confirmed from application source alone** (see fact 1) — would require inspecting the `Microsoft.ML.Tokenizers` 2.0.0 package internals or the actual `vocab.txt` contents, which were out of scope for this source-only review.
