using System.ComponentModel;

namespace SharePointScraper.Models;

/// <summary>One file discovered under Working Files -> Student -> Assignment.</summary>
public class SpFileRecord
{
    public string Student { get; set; } = "";
    public string Assignment { get; set; } = "";
    public string FileName { get; set; } = "";
    public string ServerRelativeUrl { get; set; } = "";
    public DateTime? LastModifiedUtc { get; set; }

    /// <summary>Computed at read time, not stored - whole seconds between LastModifiedUtc and now.
    /// Refreshes whenever the grid re-reads this row (each scan/rescan), not continuously.</summary>
    public long? SecondsSinceModified => LastModifiedUtc.HasValue
        ? (long)(DateTime.UtcNow - LastModifiedUtc.Value).TotalSeconds
        : null;

    public long SizeBytes { get; set; }

    /// <summary>URL that opens this file in its Office Online viewer/editor. Not shown as a grid
    /// column (Browsable(false)) - used only by the "open on row selection" feature.</summary>
    [Browsable(false)]
    public string OpenUrl { get; set; } = "";
}
