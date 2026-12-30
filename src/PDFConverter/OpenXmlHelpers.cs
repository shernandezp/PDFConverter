using System.Runtime.InteropServices;
using PDFConverter.Layout;

namespace PDFConverter;

/// <summary>Font registration and diagnostic hooks shared by both converters.</summary>
public static class OpenXmlHelpers
{
    static readonly Lock Gate = new();
    static Dictionary<string, string>? s_explicitFamilyMappings;
    static string? s_fontDirectory;

    /// <summary>Receives font loading and registration messages.</summary>
    public static Action<string>? FontLoadLogger { get; set; }

    /// <summary>Receives image and layout diagnostics.</summary>
    public static Action<string>? ImageLoadLogger { get; set; }

    /// <summary>Maps font family names to font files, used when a family is not installed.</summary>
    public static void RegisterFontMappings(IDictionary<string, string> mappings)
    {
        if (mappings == null) return;
        lock (Gate)
        {
            s_explicitFamilyMappings = new Dictionary<string, string>(mappings, StringComparer.OrdinalIgnoreCase);
            if (FontRegistry.IsInstalled) Install(s_fontDirectory);
        }
        FontLoadLogger?.Invoke($"Registered {mappings.Count} explicit font mappings.");
    }

    /// <summary>Installs the font registry if none is present. Safe to call repeatedly.</summary>
    public static void EnsureFontResolverInitialized()
    {
        if (FontRegistry.IsInstalled) return;
        lock (Gate)
        {
            if (!FontRegistry.IsInstalled) Install(null);
        }
    }

    /// <summary>Registers the fonts in <paramref name="dir"/> plus the platform font folders.</summary>
    public static void RegisterFontsFromDirectory(string? dir)
    {
        lock (Gate) Install(dir);
    }

    static void Install(string? directory)
    {
        s_fontDirectory = directory;
        var files = new List<string>();
        AddFontFiles(files, directory, SearchOption.TopDirectoryOnly);
        foreach (var systemDirectory in SystemFontDirectories())
            AddFontFiles(files, systemDirectory, SearchOption.AllDirectories);

        var uniqueFiles = files.Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (uniqueFiles.Count == 0 && (s_explicitFamilyMappings?.Count ?? 0) == 0)
            FontLoadLogger?.Invoke("No font files found; relying on the platform font manager.");

        try
        {
            FontRegistry.Install(new FontRegistry(uniqueFiles, s_explicitFamilyMappings, FontLoadLogger));
            FontLoadLogger?.Invoke($"Font registry installed with {uniqueFiles.Count} font files.");
        }
        catch (Exception ex) when (ex is DllNotFoundException or TypeInitializationException)
        {
            FontLoadLogger?.Invoke($"Failed to install the font registry: {ex.Message}");
        }
    }

    static void AddFontFiles(List<string> files, string? directory, SearchOption option)
    {
        if (string.IsNullOrEmpty(directory) || !Directory.Exists(directory)) return;
        try
        {
            files.AddRange(Directory.EnumerateFiles(directory, "*.ttf", option));
            files.AddRange(Directory.EnumerateFiles(directory, "*.otf", option));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            FontLoadLogger?.Invoke($"Failed to enumerate fonts in '{directory}': {ex.Message}");
        }
    }

    static IEnumerable<string> SystemFontDirectories()
    {
        var home = Environment.GetFolderPath(Environment.SpecialFolder.Personal);

        if (RuntimeInformation.IsOSPlatform(OSPlatform.Windows))
        {
            var windows = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
            if (!string.IsNullOrEmpty(windows)) yield return Path.Combine(windows, "Fonts");
            var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            if (!string.IsNullOrEmpty(localAppData))
            {
                yield return Path.Combine(localAppData, "Microsoft", "Windows", "Fonts");
                // Fonts Office downloads on demand, such as Aptos, are kept here rather than installed.
                yield return Path.Combine(localAppData, "Microsoft", "FontCache");
            }
        }
        else if (RuntimeInformation.IsOSPlatform(OSPlatform.OSX))
        {
            yield return "/System/Library/Fonts";
            yield return "/Library/Fonts";
            if (!string.IsNullOrEmpty(home)) yield return Path.Combine(home, "Library", "Fonts");
        }
        else
        {
            yield return "/usr/share/fonts";
            yield return "/usr/local/share/fonts";
            if (!string.IsNullOrEmpty(home)) yield return Path.Combine(home, ".fonts");
        }
    }
}
