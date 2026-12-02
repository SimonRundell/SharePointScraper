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
    public long SizeBytes { get; set; }

    /// <summary>URL that opens this file in its Office Online viewer/editor. Not shown as a grid
    /// column (Browsable(false)) - used only by the "open on row selection" feature.</summary>
    [Browsable(false)]
    public string OpenUrl { get; set; } = "";
}
