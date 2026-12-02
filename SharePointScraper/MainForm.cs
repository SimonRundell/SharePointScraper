using System.ComponentModel;
using System.Text;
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
    private CancellationTokenSource? _cts;

    private WebView2 _webView = null!;
    private TabControl _tabs = null!;
    private TabPage _tabSignIn = null!;
    private TabPage _tabResults = null!;
    private TextBox _txtBaseSiteUrl = null!;
    private TextBox _txtRootFolder = null!;
    private NumericUpDown _numDelay = null!;
    private NumericUpDown _numJitter = null!;
    private Button _btnGoToSite = null!;
    private Button _btnStartScan = null!;
    private Button _btnDiagnose = null!;
    private Button _btnExportCsv = null!;
    private Label _lblStatus = null!;
    private DataGridView _grid = null!;
    private TextBox _txtLog = null!;

    public MainForm()
    {
        _config = AppConfig.Load();
        InitializeComponent();
        _txtBaseSiteUrl.Text = _config.BaseSiteUrl;
        _txtRootFolder.Text = _config.RootFolderServerRelativeUrl;
        _numDelay.Value = _config.BaseDelayMs;
        _numJitter.Value = _config.JitterMs;
        _grid.DataSource = _records;
        _ = InitWebViewAsync();
    }

    private void InitializeComponent()
    {
        Text = "SharePoint Scraper - Phase 1 (file listing)";
        Width = 1150;
        Height = 780;

        var topPanel = new Panel { Dock = DockStyle.Top, Height = 80, Padding = new Padding(8) };

        var lblSite = new Label { Text = "Site base URL:", Location = new Point(8, 10), AutoSize = true };
        _txtBaseSiteUrl = new TextBox { Location = new Point(110, 7), Width = 420 };
        var lblRoot = new Label { Text = "Root folder (server-relative):", Location = new Point(8, 38), AutoSize = true };
        _txtRootFolder = new TextBox { Location = new Point(190, 35), Width = 420 };

        var lblDelay = new Label { Text = "Delay ms:", Location = new Point(620, 10), AutoSize = true };
        _numDelay = new NumericUpDown { Location = new Point(685, 7), Width = 70, Minimum = 0, Maximum = 60000, Increment = 100 };
        var lblJitter = new Label { Text = "Jitter ms:", Location = new Point(620, 38), AutoSize = true };
        _numJitter = new NumericUpDown { Location = new Point(685, 35), Width = 70, Minimum = 0, Maximum = 60000, Increment = 100 };

        _btnGoToSite = new Button { Text = "1. Go to site", Location = new Point(770, 7), Width = 110 };
        _btnGoToSite.Click += BtnGoToSite_Click;

        _btnStartScan = new Button { Text = "2. Start scan", Location = new Point(770, 37), Width = 110, Enabled = false };
        _btnStartScan.Click += BtnStartScan_Click;

        _btnDiagnose = new Button { Text = "Diagnose root", Location = new Point(890, 7), Width = 110, Enabled = false };
        _btnDiagnose.Click += BtnDiagnose_Click;

        _btnExportCsv = new Button { Text = "Export CSV", Location = new Point(1010, 7), Width = 110, Enabled = false };
        _btnExportCsv.Click += BtnExportCsv_Click;

        _lblStatus = new Label { Text = "Not signed in.", Location = new Point(1010, 40), AutoSize = true };

        topPanel.Controls.AddRange(new Control[]
        {
            lblSite, _txtBaseSiteUrl, lblRoot, _txtRootFolder,
            lblDelay, _numDelay, lblJitter, _numJitter,
            _btnGoToSite, _btnStartScan, _btnDiagnose, _btnExportCsv, _lblStatus
        });

        _tabs = new TabControl { Dock = DockStyle.Fill };
        _tabSignIn = new TabPage("1. Sign in");
        _tabResults = new TabPage("2. Results");

        _webView = new WebView2 { Dock = DockStyle.Fill };
        _tabSignIn.Controls.Add(_webView);

        var split = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal, SplitterDistance = 450 };
        _grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            AutoGenerateColumns = true,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
        };
        _txtLog = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            Font = new Font("Courier New", 9)
        };
        split.Panel1.Controls.Add(_grid);
        split.Panel2.Controls.Add(_txtLog);
        _tabResults.Controls.Add(split);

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

    private void BtnGoToSite_Click(object? sender, EventArgs e)
    {
        if (_webView.CoreWebView2 == null) return;
        _webView.CoreWebView2.Navigate(_txtBaseSiteUrl.Text.TrimEnd('/'));
        _tabs.SelectedTab = _tabSignIn;
        _btnStartScan.Enabled = true;
        _btnDiagnose.Enabled = true;
        _lblStatus.Text = "Sign in, then click Start scan.";
    }

    private async void BtnStartScan_Click(object? sender, EventArgs e)
    {
        if (_webView.CoreWebView2 == null) return;

        _config.BaseSiteUrl = _txtBaseSiteUrl.Text.TrimEnd('/');
        _config.RootFolderServerRelativeUrl = _txtRootFolder.Text;
        _config.BaseDelayMs = (int)_numDelay.Value;
        _config.JitterMs = (int)_numJitter.Value;
        _config.Save();

        _btnStartScan.Enabled = false;
        _records.Clear();
        _txtLog.Clear();
        _tabs.SelectedTab = _tabResults;
        _lblStatus.Text = "Scanning...";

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

            var results = await client.CrawlAsync(_config.BaseSiteUrl, _config.RootFolderServerRelativeUrl, _cts.Token);

            foreach (var r in results)
                _records.Add(r);

            Log($"Done. {results.Count} files found across {results.Select(r => r.Student).Distinct().Count()} students. {client.RequestCount} requests made.");
            _lblStatus.Text = $"Done - {results.Count} files.";
            _btnExportCsv.Enabled = results.Count > 0;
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
            _btnStartScan.Enabled = true;
        }
    }

    private async void BtnDiagnose_Click(object? sender, EventArgs e)
    {
        if (_webView.CoreWebView2 == null) return;

        _tabs.SelectedTab = _tabResults;
        _btnDiagnose.Enabled = false;

        try
        {
            var baseSiteUrl = _txtBaseSiteUrl.Text.TrimEnd('/');
            var initialCookies = await _webView.CoreWebView2.CookieManager.GetCookiesAsync(baseSiteUrl);
            if (initialCookies.Count == 0)
            {
                Log("No cookies found - sign in on the 'Sign in' tab first.");
                return;
            }

            var userAgent = _webView.CoreWebView2.Settings.UserAgent;
            var client = new SharePointClient(() => GetCookieHeaderAsync(baseSiteUrl), userAgent, _config, Log);

            var dump = await client.DiagnoseFolderAsync(baseSiteUrl, _txtRootFolder.Text, CancellationToken.None);
            Log(dump);
        }
        catch (Exception ex)
        {
            Log($"ERROR: {ex.Message}");
        }
        finally
        {
            _btnDiagnose.Enabled = true;
        }
    }

    private void BtnExportCsv_Click(object? sender, EventArgs e)
    {
        using var dialog = new SaveFileDialog
        {
            Filter = "CSV files (*.csv)|*.csv",
            FileName = $"StudentWork_{DateTime.Now:yyyyMMdd_HHmm}.csv"
        };
        if (dialog.ShowDialog(this) != DialogResult.OK) return;

        var sb = new StringBuilder();
        sb.AppendLine("Student,Assignment,FileName,LastModifiedUtc,SizeBytes,ServerRelativeUrl");
        foreach (var r in _records)
        {
            sb.AppendLine(string.Join(",",
                CsvField(r.Student), CsvField(r.Assignment), CsvField(r.FileName),
                CsvField(r.LastModifiedUtc?.ToString("u") ?? ""), r.SizeBytes.ToString(),
                CsvField(r.ServerRelativeUrl)));
        }

        File.WriteAllText(dialog.FileName, sb.ToString(), Encoding.UTF8);
        Log($"Exported {_records.Count} rows to {dialog.FileName}");
    }

    private static string CsvField(string value) => $"\"{value.Replace("\"", "\"\"")}\"";

    private void Log(string message)
    {
        _txtLog.AppendText($"{DateTime.Now:HH:mm:ss} {message}{Environment.NewLine}");
    }
}
