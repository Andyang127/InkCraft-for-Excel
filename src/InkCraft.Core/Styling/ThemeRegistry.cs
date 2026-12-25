using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Styling;

public sealed class ThemeDefinition
{
    public string Id { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public string[] AccentHex { get; set; } = Array.Empty<string>();
    public int[] AccentRgb { get; set; } = Array.Empty<int>();
    public string[] SeriesHex { get; set; } = Array.Empty<string>();
    public int[] SeriesRgb { get; set; } = Array.Empty<int>();
    public string[] MutedHex { get; set; } = Array.Empty<string>();
    public int[] MutedRgb { get; set; } = Array.Empty<int>();
    public string AlertHex { get; set; } = "#D62728";
    public int AlertRgb { get; set; }
}

public static class ThemeRegistry
{
    private static readonly Lazy<List<ThemeDefinition>> CachedThemes = new(LoadThemes);

    public static int HexToBgr(string hex)
    {
        var clean = (hex ?? string.Empty).Trim().TrimStart('#');
        if (clean.Length != 6)
        {
            throw new ArgumentException($"Invalid 6-digit hex color: {hex}", nameof(hex));
        }
        var r = int.Parse(clean.Substring(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        var g = int.Parse(clean.Substring(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        var b = int.Parse(clean.Substring(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture);
        return r | (g << 8) | (b << 16);
    }

    private static readonly Dictionary<string, string> ThemeAliases = new(StringComparer.OrdinalIgnoreCase)
    {
        ["ink_blue_orange"] = "fluent_modern",
        ["business_slate"] = "editorial_slate"
    };

    public static IReadOnlyList<ThemeDefinition> GetThemes() => CachedThemes.Value;

    public static string NormalizeThemeId(string? themeId)
    {
        if (string.IsNullOrWhiteSpace(themeId)) return CachedThemes.Value[0].Id;
        var clean = themeId!.Trim();
        return ThemeAliases.TryGetValue(clean, out var mapped) ? mapped : clean;
    }

    public static ThemeDefinition GetTheme(string? themeId)
    {
        var list = CachedThemes.Value;
        if (!string.IsNullOrWhiteSpace(themeId))
        {
            var resolved = NormalizeThemeId(themeId);
            var found = list.FirstOrDefault(t => string.Equals(t.Id, resolved, StringComparison.OrdinalIgnoreCase));
            if (found != null) return found;
        }
        return list[0];
    }

    private static List<ThemeDefinition> LoadThemes()
    {
        var asm = Assembly.GetExecutingAssembly();
        using var stream = asm.GetManifestResourceStream("InkCraft.Core.Resources.themes.json");
        if (stream == null)
        {
            throw new InvalidOperationException("Embedded InkCraft.Core.Resources.themes.json not found.");
        }
        using var reader = new StreamReader(stream);
        var root = JObject.Parse(reader.ReadToEnd());
        var arr = (JArray)root["themes"]!;
        return arr.Select(t =>
        {
            var accentHex = ((JArray)t["accent"]!).Select(x => x.ToString()).ToArray();
            var seriesHex = ((JArray)t["series"]!).Select(x => x.ToString()).ToArray();
            var mutedHex = ((JArray)t["muted"]!).Select(x => x.ToString()).ToArray();
            var alertHex = t["alert"]!.ToString();
            return new ThemeDefinition
            {
                Id = t["id"]!.ToString(),
                Name = t["name"]!.ToString(),
                AccentHex = accentHex,
                AccentRgb = accentHex.Select(HexToBgr).ToArray(),
                SeriesHex = seriesHex,
                SeriesRgb = seriesHex.Select(HexToBgr).ToArray(),
                MutedHex = mutedHex,
                MutedRgb = mutedHex.Select(HexToBgr).ToArray(),
                AlertHex = alertHex,
                AlertRgb = HexToBgr(alertHex)
            };
        }).ToList();
    }
}
