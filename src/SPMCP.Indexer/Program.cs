using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Options;
using SPMCP.Indexer;
using SPMCP.Indexer.ChangeTracking;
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
    cfg.IncrementalCrawlEnabled = bool.TryParse(c["SP:IncrementalCrawlEnabled"], out var inc) && inc;
    cfg.CheckpointPath = c["SP:CheckpointPath"] ?? Path.Combine(AppContext.BaseDirectory, "checkpoint", "indexer-checkpoint.json");
});

// Checkpoint store location is configurable and intentionally kept outside any publish output
// directory by default (publish/ is wiped/replaced on every publish); override via
// SP:CheckpointPath for production deployments.
builder.Services.AddSingleton<CheckpointStore>(sp => {
    var opt = sp.GetRequiredService<IOptions<SharePointOptions>>().Value;
    return new CheckpointStore(opt.CheckpointPath);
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
    public bool IncrementalCrawlEnabled { get; set; }
    public string CheckpointPath { get; set; } = "";
}