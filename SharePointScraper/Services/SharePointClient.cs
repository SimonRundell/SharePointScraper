using System.Net;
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

    /// <summary>
    /// Recursively walks Working Files -> Student -> Assignment -> Files. <paramref name="onProgress"/>,
    /// if given, is called once with (0, totalStudents) as soon as the real student count is known
    /// (right after the root folder listing), then once more per student as their tree comes in.
    /// </summary>
    public async Task<List<SpFileRecord>> CrawlAsync(string baseSiteUrl, string rootFolderServerRelativeUrl, CancellationToken ct, Action<int, int>? onProgress = null)
    {
        var results = new List<SpFileRecord>();

        var studentFolders = await GetFoldersAsync(baseSiteUrl, rootFolderServerRelativeUrl, ct);

        if (studentFolders.Count == 0)
        {
            _log("Still no student folders after a retry. Something other than the usual empty-result " +
                 "flakiness is wrong.");
            return results;
        }

        onProgress?.Invoke(0, studentFolders.Count);

        for (var i = 0; i < studentFolders.Count; i++)
        {
            var student = studentFolders[i];
            ct.ThrowIfCancellationRequested();
            var assignments = await GetStudentTreeAsync(baseSiteUrl, student.ServerRelativeUrl, ct);
            foreach (var (assignmentName, files) in assignments)
            {
                foreach (var file in files)
                {
                    results.Add(new SpFileRecord
                    {
                        Student = student.Name,
                        Assignment = assignmentName,
                        FileName = file.Name,
                        ServerRelativeUrl = file.ServerRelativeUrl,
                        LastModifiedUtc = file.TimeLastModified,
                        SizeBytes = long.TryParse(file.Length, out var len) ? len : 0,
                        OpenUrl = !string.IsNullOrEmpty(file.ServerRedirectedEmbedUrl)
                            ? file.ServerRedirectedEmbedUrl
                            : $"{new Uri(baseSiteUrl).GetLeftPart(UriPartial.Authority)}{file.ServerRelativeUrl}?web=1"
                    });
                }
            }
            onProgress?.Invoke(i + 1, studentFolders.Count);
        }

        return results;
    }

    private async Task<List<FolderDto>> GetFoldersAsync(string baseSiteUrl, string serverRelativeUrl, CancellationToken ct)
    {
        var url = $"{baseSiteUrl}/_api/web/GetFolderByServerRelativeUrl('{Uri.EscapeDataString(serverRelativeUrl)}')/Folders?$select=Name,ServerRelativeUrl,ItemCount";
        var items = await GetListWithEmptyRetryAsync<FolderDto>(url, serverRelativeUrl, ct);
        return items.Where(f => f.Name != "Forms" && !f.Name.StartsWith('_')).ToList();
    }

    /// <summary>
    /// Pulls a student's whole assignment-folder/file tree in one request via nested $expand,
    /// instead of one /Folders call plus one /Files call per assignment folder (~1+N requests per
    /// student down to 1). Same empty-result-retries-once safety net as the plain folder listing,
    /// since the underlying flakiness (front-end node hasn't resolved claims yet) is the same.
    /// </summary>
    private async Task<List<(string AssignmentName, List<FileDto> Files)>> GetStudentTreeAsync(string baseSiteUrl, string serverRelativeUrl, CancellationToken ct)
    {
        var url = $"{baseSiteUrl}/_api/web/GetFolderByServerRelativeUrl('{Uri.EscapeDataString(serverRelativeUrl)}')" +
                  "?$expand=Folders,Folders/Files" +
                  "&$select=Folders/Name,Folders/ServerRelativeUrl,Folders/Files/Name,Folders/Files/ServerRelativeUrl,Folders/Files/TimeLastModified,Folders/Files/Length,Folders/Files/ServerRedirectedEmbedUrl";

        var json = await GetWithThrottleAsync(url, ct);
        var doc = JsonSerializer.Deserialize<StudentTreeDto>(json) ?? new StudentTreeDto();
        var assignments = doc.Folders.Where(f => f.Name != "Forms" && !f.Name.StartsWith('_')).ToList();

        if (assignments.Count == 0)
        {
            _log($"  -> empty assignment list for '{serverRelativeUrl}', retrying once after a short pause...");
            await Task.Delay(TimeSpan.FromSeconds(4), ct);
            json = await GetWithThrottleAsync(url, ct);
            doc = JsonSerializer.Deserialize<StudentTreeDto>(json) ?? new StudentTreeDto();
            assignments = doc.Folders.Where(f => f.Name != "Forms" && !f.Name.StartsWith('_')).ToList();
        }

        return assignments.Select(a => (a.Name, a.Files)).ToList();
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

            var responseBody = await response.Content.ReadAsStringAsync(ct);
            _log($"  body: {responseBody}");
            return responseBody;
        }

        throw new InvalidOperationException($"Exceeded max retries calling {url}");
    }

    private class ODataList<T>
    {
        // SharePoint's REST envelope wraps the collection as lowercase "value" - every Diagnose dump
        // shows this (e.g. {"value":[...]}). System.Text.Json's Deserialize is case-sensitive by
        // default, so without this attribute "value" never binds to this PascalCase property: Value
        // silently stays at its "= new()" default (empty), with no exception. That's the real cause
        // of every "Start scan returns 0 folders" result - Diagnose never showed it because it only
        // ever dumps the raw response text and never deserializes it.
        [System.Text.Json.Serialization.JsonPropertyName("value")]
        public List<T> Value { get; set; } = new();
    }

    private class FolderDto
    {
        public string Name { get; set; } = "";
        public string ServerRelativeUrl { get; set; } = "";
    }

    private class StudentTreeDto
    {
        public List<AssignmentFolderDto> Folders { get; set; } = new();
    }

    private class AssignmentFolderDto
    {
        public string Name { get; set; } = "";
        public string ServerRelativeUrl { get; set; } = "";
        public List<FileDto> Files { get; set; } = new();
    }

    private class FileDto
    {
        public string Name { get; set; } = "";
        public string ServerRelativeUrl { get; set; } = "";
        public DateTime TimeLastModified { get; set; }
        public string Length { get; set; } = "0";
        public string ServerRedirectedEmbedUrl { get; set; } = "";
    }

}
