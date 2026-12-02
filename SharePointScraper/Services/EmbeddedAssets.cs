using System.Reflection;

namespace SharePointScraper.Services;

/// <summary>
/// Loads the app icon and Exeter College logo from resources embedded in the assembly itself, rather
/// than loose files copied next to the exe. `dotnet publish -p:PublishSingleFile=true` bundles the
/// managed assembly into one exe but does NOT bundle plain Content/None files - those stay as separate
/// files in the publish folder, so the app only worked as long as the exe stayed next to them. Embedding
/// the bytes into the assembly makes the published exe genuinely standalone, movable on its own.
/// </summary>
public static class EmbeddedAssets
{
    public static Icon? LoadIcon(string fileName) => Load(fileName, stream => new Icon(stream));

    public static Image? LoadImage(string fileName) => Load(fileName, Image.FromStream);

    private static T? Load<T>(string fileName, Func<Stream, T> factory) where T : class
    {
        var asm = Assembly.GetExecutingAssembly();
        var resourceName = asm.GetManifestResourceNames()
            .FirstOrDefault(n => n.EndsWith(fileName, StringComparison.OrdinalIgnoreCase));
        if (resourceName == null) return null;

        using var stream = asm.GetManifestResourceStream(resourceName);
        return stream == null ? null : factory(stream);
    }
}
