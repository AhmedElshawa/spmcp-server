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
