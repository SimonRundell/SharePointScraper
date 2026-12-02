using System.ComponentModel;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using SharePointScraper.Config;
using SharePointScraper.Models;
using SharePointScraper.Services;

namespace SharePointScraper;

public class MainForm : Form
{
    private readonly AppConfig _config;
    private readonly BindingList<SpFileRecord> _records = new();
    private readonly FileLogger _fileLogger = new();
    private CancellationTokenSource? _cts;
    private CancellationTokenSource? _signInPollCts;
    private CancellationTokenSource? _monitorCts;
    private bool _scanning;
    private string? _lastOpenedUrl;
    private DocumentViewerForm? _viewerForm;
    // Populating _records programmatically (initial scan, periodic rescan) can trigger DataGridView's
    // automatic "select the first row" behaviour, which otherwise fires Grid_SelectionChanged and opens
    // a student's document the user never actually clicked on. Set around every such population.
    private bool _suppressSelectionHandling;

    private WebView2 _webView = null!;
    private TabControl _tabs = null!;
    private TabPage _tabSignIn = null!;
    private TabPage _tabResults = null!;
    private Button _btnGoToSite = null!;
    private Button _btnSettings = null!;
    private Button _btnAbout = null!;
    private Label _lblStatus = null!;
    private ProgressBar _progressBar = null!;
    private Label _lblProgress = null!;
    private DataGridView _grid = null!;

    public MainForm()
    {
        _config = AppConfig.Load();
        InitializeComponent();
        _grid.DataSource = _records;
        // AutoGenerateColumns builds columns synchronously on DataSource assignment, so they exist
        // from here on regardless of row count - only the first (Student) column stays editable,
        // everything else is display-only.
        for (var i = 0; i < _grid.Columns.Count; i++)
            _grid.Columns[i].ReadOnly = i != 0;
        _grid.Columns[nameof(SpFileRecord.ServerRelativeUrl)].Visible = false;
        _grid.Columns[nameof(SpFileRecord.LastModifiedUtc)].HeaderText = "Last Modified";
        _grid.Columns[nameof(SpFileRecord.SizeBytes)].HeaderText = "Size (Bytes)";
        _grid.Columns[nameof(SpFileRecord.SecondsSinceModified)].HeaderText = "Seconds Since Modified";
        _grid.CellFormatting += Grid_CellFormatting;
        UpdateGoToSiteButtonText();
        Log($"Logging full run detail to {_fileLogger.FilePath}");
        _ = InitWebViewAsync();
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        _monitorCts?.Cancel();
        _fileLogger.Dispose();
        base.OnFormClosed(e);
    }

    private void InitializeComponent()
    {
        AutoScaleMode = AutoScaleMode.Font;
        Text = "SharePoint Scraper";
        Width = 1150;
        Height = 780;

        var iconPath = Path.Combine(AppContext.BaseDirectory, "SharePointScraper.ico");
        if (File.Exists(iconPath)) Icon = new Icon(iconPath);

        var topPanel = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding(8),
            WrapContents = false
        };

        _btnGoToSite = new Button { Text = "Go to site", AutoSize = true, Margin = new Padding(3) };
        _btnGoToSite.Click += BtnGoToSite_Click;

        _btnSettings = new Button { Text = "Settings", AutoSize = true, Margin = new Padding(3) };
        _btnSettings.Click += BtnSettings_Click;

        _btnAbout = new Button { Text = "About", AutoSize = true, Margin = new Padding(3) };
        _btnAbout.Click += (_, _) =>
        {
            using var dlg = new AboutForm();
            dlg.ShowDialog(this);
        };

        _lblStatus = new Label { Text = "Not signed in.", AutoSize = true, Margin = new Padding(12, 8, 3, 3) };
        _progressBar = new ProgressBar { Width = 200, Margin = new Padding(12, 5, 3, 3) };
        _lblProgress = new Label { Text = "", AutoSize = true, Margin = new Padding(6, 8, 3, 3) };

        topPanel.Controls.Add(_btnGoToSite);
        topPanel.Controls.Add(_btnSettings);
        topPanel.Controls.Add(_btnAbout);
        topPanel.Controls.Add(_lblStatus);
        topPanel.Controls.Add(_progressBar);
        topPanel.Controls.Add(_lblProgress);

        _tabs = new TabControl { Dock = DockStyle.Fill };
        _tabSignIn = new TabPage("Sign in");
        _tabResults = new TabPage("Results");

        _webView = new WebView2 { Dock = DockStyle.Fill };
        _tabSignIn.Controls.Add(_webView);

        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        };
        _grid.SelectionChanged += Grid_SelectionChanged;
        _tabResults.Controls.Add(_grid);

        _tabs.TabPages.Add(_tabSignIn);
        _tabs.TabPages.Add(_tabResults);

        Controls.Add(_tabs);
        Controls.Add(topPanel);
    }

    /// <summary>Pulls the current cookie jar for the given URL from WebView2, fresh, every time it's called.</summary>
    private async Task<string> GetCookieHeaderAsync(string url)
    {
        var cookies = await _webView.CoreWebView2.CookieManager.GetCookiesAsync(url);
        return string.Join("; ", cookies.Select(c => $"{c.Name}={c.Value}"));
    }

    private async Task InitWebViewAsync()
    {
        await _webView.EnsureCoreWebView2Async();
        Log("WebView2 ready. Click 'Go to site' to sign in.");
    }

    private void BtnSettings_Click(object? sender, EventArgs e)
    {
        using var dlg = new SettingsForm(_config);
        dlg.ShowDialog(this);
        UpdateGoToSiteButtonText();
        _grid.Refresh(); // picks up a changed date format immediately rather than waiting for the next scan
    }

    private void UpdateGoToSiteButtonText() => _btnGoToSite.Text = $"Load {_config.SelectedClassName}";

    /// <summary>Formats LastModifiedUtc for display using the configurable date format, converted to
    /// local time. Done here rather than baked into the model so changing the format in Settings takes
    /// effect immediately without needing a fresh scan.</summary>
    private void Grid_CellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (_grid.Columns[e.ColumnIndex].Name != nameof(SpFileRecord.LastModifiedUtc)) return;
        if (e.Value is not DateTime dt) return;

        e.Value = dt.ToLocalTime().ToString(_config.DateFormat);
        e.FormattingApplied = true;
    }

    private void BtnGoToSite_Click(object? sender, EventArgs e)
    {
        if (_webView.CoreWebView2 == null) return;
        _webView.CoreWebView2.Navigate(_config.BaseSiteUrl);
        _tabs.SelectedTab = _tabSignIn;
        _lblStatus.Text = "Sign in - scan starts automatically once signed in.";

        _signInPollCts?.Cancel();
        _signInPollCts = new CancellationTokenSource();
        _ = PollForSignInAsync(_signInPollCts.Token);
    }

    /// <summary>
    /// Polls once a second for up to 2 minutes for the WebView2 page to be sitting on the target
    /// site's own host (not login.microsoftonline.com/ADFS) with a FedAuth session cookie present,
    /// then starts the scan itself. Polling instead of relying on a single NavigationCompleted check:
    /// that event isn't guaranteed to fire again after the final landing (SSO's last hop can be
    /// client-side routing with no further top-level navigation), and even when it does fire, FedAuth
    /// isn't guaranteed to be set yet at that exact instant - either way a one-shot check can miss it
    /// with nothing to retry it. A fresh "Go to site" click cancels any previous poll still running.
    /// </summary>
    private async Task PollForSignInAsync(CancellationToken ct)
    {
        var baseSiteUrl = _config.BaseSiteUrl;
        if (!Uri.TryCreate(baseSiteUrl, UriKind.Absolute, out var targetUri)) return;

        try
        {
            for (var i = 0; i < 120; i++)
            {
                await Task.Delay(1000, ct);
                if (_scanning || _webView.CoreWebView2 == null) continue;
                if (!Uri.TryCreate(_webView.CoreWebView2.Source, UriKind.Absolute, out var currentUri)) continue;
                if (!string.Equals(currentUri.Host, targetUri.Host, StringComparison.OrdinalIgnoreCase)) continue;

                var cookies = await _webView.CoreWebView2.CookieManager.GetCookiesAsync(baseSiteUrl);
                if (!cookies.Any(c => c.Name == "FedAuth")) continue;

                Log("Auto-detected sign-in complete (site host + FedAuth cookie) - starting scan automatically.");
                await RunScanAsync();
                return;
            }

            Log("Gave up waiting for sign-in after 2 minutes - click 'Go to site' again once signed in to retry.");
        }
        catch (OperationCanceledException)
        {
            // superseded by a newer "Go to site" click
        }
    }

    private async Task RunScanAsync()
    {
        if (_scanning || _webView.CoreWebView2 == null) return;
        _scanning = true;
        _monitorCts?.Cancel();
        // Stays true until after the tab switch in `finally` below, not just around the _records.Add
        // loop - switching to the Results tab hands the grid focus, and a freshly-focused DataGridView
        // with no CurrentCell auto-selects cell (0,0) to stay keyboard-navigable, firing
        // SelectionChanged *again* after the population loop's own suppression window had already
        // closed. That second, later event was what kept opening the first student automatically.
        _suppressSelectionHandling = true;

        _records.Clear();
        // Deliberately NOT switching to the Results tab here (unlike the crawl itself). Comparing
        // cookie names showed requests made while the Sign-in tab is hidden are consistently missing
        // the "SPWorkLoadAttribution" cookie, which looks like it's kept alive by JS on the signed-in
        // page that pauses its own refresh once the WinForms TabControl hides that tab (document goes
        // hidden). Keeping the Sign-in tab (and so the live page) visible for the whole crawl avoids
        // that - see PROGRESS.md. The tab only flips to Results once the crawl finishes, in `finally`.
        _lblStatus.Text = "Loading...";
        _progressBar.Value = 0;
        _progressBar.Maximum = 25; // placeholder cap until the real student count is known - see OnProgress
        _lblProgress.Text = "";
        Cursor = Cursors.WaitCursor;

        try
        {
            var initialCookies = await _webView.CoreWebView2.CookieManager.GetCookiesAsync(_config.BaseSiteUrl);
            if (initialCookies.Count == 0)
            {
                Log("No cookies found for that site - make sure you've signed in on the 'Sign in' tab first.");
                _lblStatus.Text = "Not signed in.";
                return;
            }

            var userAgent = _webView.CoreWebView2.Settings.UserAgent;
            var client = new SharePointClient(() => GetCookieHeaderAsync(_config.BaseSiteUrl), userAgent, _config, Log);
            _cts = new CancellationTokenSource();

            var results = await client.CrawlAsync(_config.BaseSiteUrl, _config.RootFolderServerRelativeUrl, _cts.Token, OnProgress);

            var latestPerStudent = results
                .GroupBy(r => r.Student)
                .Select(g => g.OrderByDescending(r => r.LastModifiedUtc ?? DateTime.MinValue).First())
                .OrderBy(r => r.Student)
                .ToList();

            foreach (var r in latestPerStudent)
                _records.Add(r);

            Log($"Done. {results.Count} files scanned across {results.Select(r => r.Student).Distinct().Count()} students " +
                $"- showing each student's most recently modified file. {client.RequestCount} requests made.");
            _lblStatus.Text = "Loading...";

            if (latestPerStudent.Count > 0)
            {
                _monitorCts = new CancellationTokenSource();
                _ = RescanPeriodicallyAsync(client, _monitorCts.Token);
            }
        }
        catch (OperationCanceledException)
        {
            Log("Scan cancelled.");
            _lblStatus.Text = "Cancelled.";
        }
        catch (Exception ex)
        {
            Log($"ERROR: {ex.Message}");
            _lblStatus.Text = "Error - see log.";
        }
        finally
        {
            Cursor = Cursors.Default;
            _tabs.SelectedTab = _tabResults;
            _grid.ClearSelection();
            _grid.CurrentCell = null;
            _suppressSelectionHandling = false;
            _scanning = false;
        }
    }

    /// <summary>
    /// Progress callback passed down into SharePointClient.CrawlAsync - fires once with the real
    /// student count right after the root folder listing comes back (replacing the 25 placeholder),
    /// then once per student as their tree is pulled in. Runs on the UI thread already (invoked from
    /// CrawlAsync's async continuations, same as every other UI touch in this class).
    /// </summary>
    private void OnProgress(int done, int total)
    {
        _progressBar.Maximum = Math.Max(total, 1);
        _progressBar.Value = Math.Min(done, _progressBar.Maximum);
        _lblProgress.Text = $"{done} / {total} students";
    }

    /// <summary>
    /// Every MonitorIntervalMinutes, re-runs the full crawl (now cheap - ~1 request/student via
    /// GetStudentTreeAsync's $expand, a few seconds total) and reconciles the grid against the fresh
    /// per-student latest-file results: updates a student's row if their latest file or its
    /// last-modified time changed (including switching to a *different*, newer file - unlike the old
    /// per-file-only check), adds a row for any student not seen before. Logs every change. Cancelled
    /// whenever a fresh scan starts or the app closes.
    /// </summary>
    private async Task RescanPeriodicallyAsync(SharePointClient client, CancellationToken ct)
    {
        var intervalMs = Math.Max(1, _config.MonitorIntervalMinutes) * 60_000;
        Log($"Re-scanning every {_config.MonitorIntervalMinutes} min to catch new or changed files.");

        try
        {
            while (true)
            {
                await Task.Delay(intervalMs, ct);

                Cursor = Cursors.WaitCursor;
                _lblStatus.Text = "Loading...";
                try
                {
                    var results = await client.CrawlAsync(_config.BaseSiteUrl, _config.RootFolderServerRelativeUrl, ct, OnProgress);
                    var latestPerStudent = results
                        .GroupBy(r => r.Student)
                        .Select(g => g.OrderByDescending(r => r.LastModifiedUtc ?? DateTime.MinValue).First())
                        .OrderBy(r => r.Student)
                        .ToList();

                    Log($"Rescan: {results.Count} files across {latestPerStudent.Count} students. {client.RequestCount} requests made so far.");

                    _suppressSelectionHandling = true;
                    try
                    {
                        foreach (var latest in latestPerStudent)
                        {
                            var index = -1;
                            for (var i = 0; i < _records.Count; i++)
                            {
                                if (_records[i].Student == latest.Student) { index = i; break; }
                            }

                            if (index < 0)
                            {
                                Log($"  NEW STUDENT: {latest.Student} - '{latest.FileName}'");
                                _records.Add(latest);
                                continue;
                            }

                            var existing = _records[index];
                            if (existing.ServerRelativeUrl == latest.ServerRelativeUrl && existing.LastModifiedUtc == latest.LastModifiedUtc)
                                continue;

                            Log($"  CHANGE: {latest.Student} - '{existing.FileName}' ({existing.LastModifiedUtc:u}) -> '{latest.FileName}' ({latest.LastModifiedUtc:u})");
                            existing.Assignment = latest.Assignment;
                            existing.FileName = latest.FileName;
                            existing.ServerRelativeUrl = latest.ServerRelativeUrl;
                            existing.LastModifiedUtc = latest.LastModifiedUtc;
                            existing.SizeBytes = latest.SizeBytes;
                            existing.OpenUrl = latest.OpenUrl;
                            _records.ResetItem(index);
                        }
                    }
                    finally
                    {
                        _suppressSelectionHandling = false;
                    }
                }
                finally
                {
                    Cursor = Cursors.Default;
                    _lblStatus.Text = "Loading...";
                }
            }
        }
        catch (OperationCanceledException)
        {
            // superseded by a new scan, or the app closing
        }
    }

    /// <summary>
    /// Selecting a different row opens its file live in the student's Office Online editor, in a
    /// reused secondary window - the core point of the app: watch (and comment on, as an editor)
    /// a student's document as they work on it, without leaving the results grid.
    /// </summary>
    private void Grid_SelectionChanged(object? sender, EventArgs e)
    {
        if (_suppressSelectionHandling) return;
        if (_grid.CurrentRow?.DataBoundItem is not SpFileRecord record) return;
        if (string.IsNullOrEmpty(record.OpenUrl) || record.OpenUrl == _lastOpenedUrl) return;
        _lastOpenedUrl = record.OpenUrl;

        if (_viewerForm == null || _viewerForm.IsDisposed)
        {
            _viewerForm = new DocumentViewerForm();
            _viewerForm.FormClosed += (_, _) => _viewerForm = null;
            _viewerForm.Show(this);
        }

        _viewerForm.Text = $"{record.Student} - {record.FileName}";
        _ = _viewerForm.NavigateAsync(record.OpenUrl);
    }

    private void Log(string message) => _fileLogger.WriteLine(message);
}
