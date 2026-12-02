using Microsoft.Web.WebView2.WinForms;
using SharePointScraper.Services;

namespace SharePointScraper;

/// <summary>
/// Secondary window showing one student's document live in its Office Online viewer/editor.
/// Its WebView2 uses the default environment (same as the main sign-in WebView2, same default
/// user-data folder), so it shares the signed-in session automatically - no second sign-in.
/// Reused across row selections rather than recreated each time (see MainForm.Grid_SelectionChanged).
/// </summary>
public class DocumentViewerForm : Form
{
    private readonly WebView2 _webView;

    public DocumentViewerForm()
    {
        Width = 1200;
        Height = 900;
        StartPosition = FormStartPosition.CenterParent;

        var appIcon = EmbeddedAssets.LoadIcon("SharePointScraper.ico");
        if (appIcon != null) Icon = appIcon;

        _webView = new WebView2 { Dock = DockStyle.Fill };
        Controls.Add(_webView);
    }

    public async Task NavigateAsync(string url)
    {
        await _webView.EnsureCoreWebView2Async();
        _webView.CoreWebView2.Navigate(url);
    }
}
