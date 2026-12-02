using System.Text.Json;

namespace SharePointScraper.Config;

/// <summary>Settings loaded from .config.json next to the executable. Created with defaults on first run.</summary>
public class AppConfig
{
    /// <summary>The two known subfolder structures under a class site - picked in Settings, not typed.</summary>
    public static readonly string[] FolderSuffixOptions = { "Student Work/Working Files", "Student Work/Submitted Files" };

    public string TenantRootUrl { get; set; } = "https://adexecollacuk.sharepoint.com";
    public List<string> ClassNames { get; set; } = new() { "U2FTUCO06A", "U2FTUCO06B" };
    public string SelectedClassName { get; set; } = "U2FTUCO06A";
    public string SelectedFolderSuffix { get; set; } = FolderSuffixOptions[0];
    public int BaseDelayMs { get; set; } = 200;
    public int JitterMs { get; set; } = 300;
    public int MaxRetries { get; set; } = 5;
    public int MonitorIntervalMinutes { get; set; } = 5;

    /// <summary>.NET custom date/time format string used to display LastModified in the grid.
    /// Default matches the Europe/London (en-GB) convention: dd/MM/yyyy, 24-hour clock.</summary>
    public string DateFormat { get; set; } = "dd/MM/yyyy HH:mm";

    /// <summary>Built from TenantRootUrl + SelectedClassName - not stored directly, so it's always
    /// in sync with whichever class is currently selected in Settings.</summary>
    public string BaseSiteUrl => $"{TenantRootUrl}/sites/{SelectedClassName}";

    /// <summary>Built from SelectedClassName + SelectedFolderSuffix - see BaseSiteUrl.</summary>
    public string RootFolderServerRelativeUrl => $"/sites/{SelectedClassName}/{SelectedFolderSuffix}";

    private static readonly string ConfigPath = Path.Combine(AppContext.BaseDirectory, ".config.json");

    public static AppConfig Load()
    {
        if (!File.Exists(ConfigPath))
        {
            var defaults = new AppConfig();
            defaults.Save();
            return defaults;
        }

        var json = File.ReadAllText(ConfigPath);
        return JsonSerializer.Deserialize<AppConfig>(json) ?? new AppConfig();
    }

    public void Save()
    {
        var json = JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(ConfigPath, json);
    }
}
