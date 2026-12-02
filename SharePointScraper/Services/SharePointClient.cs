using System.Net;
using System.Text;
using System.Text.Json;
using SharePointScraper.Config;
using SharePointScraper.Models;

namespace SharePointScraper.Services;

/// <summary>
/// Walks a SharePoint document library via the classic REST API (_api/web/...), authenticated
/// with cookies lifted from an interactively signed-in WebView2 session. Every request is
/// serialized and throttled - the previous ban was triggered by request rate, not volume.
/// </summary>
public class SharePointClient
{
    private readonly HttpClient _http;
    private readonly AppConfig _config;
    private readonly Random _jitter = new();
    private readonly Action<string> _log;
    private readonly Func<Task<string>> _getCookieHeader;

    public int RequestCount { get; private set; }

    /// <param name="getCookieHeader">
    /// Called fresh before every request to pull the current "name=value; ..." cookie header
    /// straight from WebView2's live cookie jar. A snapshot taken once and reused for a whole
    /// multi-minute crawl was observed to sometimes be an incomplete/stale set even though it
    /// looks syntactically valid - re-fetching per request avoids that.
    /// </param>
    public SharePointClient(Func<Task<string>> getCookieHeader, string userAgent, AppConfig config, Action<string> log)
    {
        _config = config;
        _log = log;
        _getCookieHeader = getCookieHeader;

        _http = new HttpClient();
        _http.DefaultRequestHeaders.Add("Accept", "application/json;odata=nometadata");
        _http.DefaultRequestHeaders.Add("User-Agent", userAgent);
        _http.Timeout = TimeSpan.FromSeconds(30);
    }

    /// <summary>Recursively walks Working Files -> Student -> Assignment -> Files.</summary>
    public async Task<List<SpFileRecord>> CrawlAsync(string baseSiteUrl, string rootFolderServerRelativeUrl, CancellationToken ct)
    {
        var results = new List<SpFileRecord>();

        var studentFolders = await GetFoldersAsync(baseSiteUrl, rootFolderServerRelativeUrl, ct);

        if (studentFolders.Count == 0)
        {
            _log("Still no student folders after a retry. Something other than the usual empty-result " +
                 "flakiness is wrong - try 'Diagnose root' to check the raw response.");
            return results;
        }

        foreach (var student in studentFolders)
        {
            ct.ThrowIfCancellationRequested();
            var assignmentFolders = await GetFoldersAsync(baseSiteUrl, student.ServerRelativeUrl, ct);
            foreach (var assignment in assignmentFolders)
            {
                ct.ThrowIfCancellationRequested();
                var files = await GetFilesAsync(baseSiteUrl, assignment.ServerRelativeUrl, ct);
                foreach (var file in files)
                {
                    results.Add(new SpFileRecord
                    {
                        Student = student.Name,
                        Assignment = assignment.Name,
                        FileName = file.Name,
                        ServerRelativeUrl = file.ServerRelativeUrl,
                        LastModifiedUtc = file.TimeLastModified,
                        SizeBytes = long.TryParse(file.Length, out var len) ? len : 0
                    });
                }
            }
        }

        return results;
    }

    /// <summary>Raw dump of a folder's own properties plus its Folders and Files collections - used to
    /// work out whether a level in the tree is real subfolders or just a metadata-grouped view.</summary>
    public async Task<string> DiagnoseFolderAsync(string baseSiteUrl, string serverRelativeUrl, CancellationToken ct)
    {
        var encoded = Uri.EscapeDataString(serverRelativeUrl);
        var sb = new StringBuilder();

        var folderJson = await GetWithThrottleAsync(
            $"{baseSiteUrl}/_api/web/GetFolderByServerRelativeUrl('{encoded}')?$select=Name,ServerRelativeUrl,ItemCount,Exists", ct);
        sb.AppendLine("FOLDER PROPERTIES:").AppendLine(folderJson).AppendLine();

        var foldersJson = await GetWithThrottleAsync(
            $"{baseSiteUrl}/_api/web/GetFolderByServerRelativeUrl('{encoded}')/Folders?$select=Name,ServerRelativeUrl,ItemCount", ct);
        sb.AppendLine("SUBFOLDERS:").AppendLine(foldersJson).AppendLine();

        var filesJson = await GetWithThrottleAsync(
            $"{baseSiteUrl}/_api/web/GetFolderByServerRelativeUrl('{encoded}')/Files?$select=Name,ServerRelativeUrl,TimeLastModified", ct);
        sb.AppendLine("FILES:").AppendLine(filesJson);

        return sb.ToString();
    }

    private async Task<List<FolderDto>> GetFoldersAsync(string baseSiteUrl, string serverRelativeUrl, CancellationToken ct)
    {
        var url = $"{baseSiteUrl}/_api/web/GetFolderByServerRelativeUrl('{Uri.EscapeDataString(serverRelativeUrl)}')/Folders?$select=Name,ServerRelativeUrl,ItemCount";
        var items = await GetListWithEmptyRetryAsync<FolderDto>(url, serverRelativeUrl, ct);
        return items.Where(f => f.Name != "Forms" && !f.Name.StartsWith('_')).ToList();
    }

    private async Task<List<FileDto>> GetFilesAsync(string baseSiteUrl, string serverRelativeUrl, CancellationToken ct)
    {
        var url = $"{baseSiteUrl}/_api/web/GetFolderByServerRelativeUrl('{Uri.EscapeDataString(serverRelativeUrl)}')/Files?$select=Name,ServerRelativeUrl,TimeLastModified,Length";
        return await GetListWithEmptyRetryAsync<FileDto>(url, serverRelativeUrl, ct);
    }

    /// <summary>
    /// SharePoint's front-end farm has no guaranteed session affinity - a request can land on a node
    /// that hasn't yet resolved permissions/claims for this account against this library, and responds
    /// with a well-formed but empty result instead of an error. A genuinely empty folder is also valid,
    /// so this retries an empty result exactly once (not a loop) rather than assuming either case.
    /// </summary>
    private async Task<List<T>> GetListWithEmptyRetryAsync<T>(string url, string context, CancellationToken ct)
    {
        var json = await GetWithThrottleAsync(url, ct);
        var doc = JsonSerializer.Deserialize<ODataList<T>>(json) ?? new ODataList<T>();
        if (doc.Value.Count > 0) return doc.Value;

        _log($"  -> empty result for '{context}', retrying once after a short pause...");
        await Task.Delay(TimeSpan.FromSeconds(4), ct);
        json = await GetWithThrottleAsync(url, ct);
        doc = JsonSerializer.Deserialize<ODataList<T>>(json) ?? new ODataList<T>();
        return doc.Value;
    }

    private async Task<string> GetWithThrottleAsync(string url, CancellationToken ct)
    {
        var delay = _config.BaseDelayMs + _jitter.Next(_config.JitterMs);
        await Task.Delay(delay, ct);

        for (var attempt = 0; attempt <= _config.MaxRetries; attempt++)
        {
            RequestCount++;
            var cookieHeader = await _getCookieHeader();
            var cookieNames = string.Join(",", cookieHeader.Split("; ", StringSplitOptions.RemoveEmptyEntries)
                .Select(c => c.Split('=')[0]));
            _log($"[{RequestCount}] GET {url}  (cookies: {cookieNames})");

            using var request = new HttpRequestMessage(HttpMethod.Get, url);
            request.Headers.Add("Cookie", cookieHeader);
            using var response = await _http.SendAsync(request, ct);

            var diag = string.Join(" ", new[] { "SPRequestGuid", "X-SharePointHealthScore", "Cache-Control", "Age", "X-MSEdge-Ref" }
                .Select(h => response.Headers.TryGetValues(h, out var v) ? $"{h}={string.Join(",", v)}" : null)
                .Where(s => s != null));
            _log($"  <- {(int)response.StatusCode} {response.ReasonPhrase} {diag}");

            if (response.StatusCode == HttpStatusCode.TooManyRequests || response.StatusCode == HttpStatusCode.ServiceUnavailable)
            {
                var retryAfter = response.Headers.RetryAfter?.Delta ?? TimeSpan.FromSeconds(Math.Pow(2, attempt + 1));
                _log($"  -> throttled ({(int)response.StatusCode}), backing off {retryAfter.TotalSeconds:F0}s");
                await Task.Delay(retryAfter, ct);
                continue;
            }

            if (!response.IsSuccessStatusCode)
            {
                var body = await response.Content.ReadAsStringAsync(ct);
                throw new InvalidOperationException($"{(int)response.StatusCode} {response.ReasonPhrase} calling {url}: {body}");
            }

            return await response.Content.ReadAsStringAsync(ct);
        }

        throw new InvalidOperationException($"Exceeded max retries calling {url}");
    }

    private class ODataList<T>
    {
        public List<T> Value { get; set; } = new();
    }

    private class FolderDto
    {
        public string Name { get; set; } = "";
        public string ServerRelativeUrl { get; set; } = "";
    }

    private class FileDto
    {
        public string Name { get; set; } = "";
        public string ServerRelativeUrl { get; set; } = "";
        public DateTime TimeLastModified { get; set; }
        public string Length { get; set; } = "0";
    }
}
