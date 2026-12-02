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
}
