using System.Text.Json;

namespace SharePointScraper.Config;

/// <summary>Settings loaded from .config.json next to the executable. Created with defaults on first run.</summary>
public class AppConfig
{
    public string BaseSiteUrl { get; set; } = "https://adexecollacuk.sharepoint.com/sites/U2FTUCO06A";
    public string RootFolderServerRelativeUrl { get; set; } = "/sites/U2FTUCO06A/Student Work/Working Files";
    public int BaseDelayMs { get; set; } = 750;
    public int JitterMs { get; set; } = 500;
    public int MaxRetries { get; set; } = 5;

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
