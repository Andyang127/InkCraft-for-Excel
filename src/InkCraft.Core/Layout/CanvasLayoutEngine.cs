using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Layout;

public readonly struct CanvasRect
{
    public double LeftPt { get; }
    public double TopPt { get; }
    public double WidthPt { get; }
    public double HeightPt { get; }
    public double RightPt => LeftPt + WidthPt;
    public double BottomPt => TopPt + HeightPt;

    public CanvasRect(double leftPt, double topPt, double widthPt, double heightPt)
    {
        LeftPt = leftPt;
        TopPt = topPt;
        WidthPt = widthPt;
        HeightPt = heightPt;
    }

    public bool Intersects(CanvasRect other, double paddingPt = 0)
    {
        return LeftPt < other.RightPt + paddingPt &&
               RightPt + paddingPt > other.LeftPt &&
               TopPt < other.BottomPt + paddingPt &&
               BottomPt + paddingPt > other.TopPt;
    }
}

public sealed class CanvasPresetDefinition
{
    public string Id { get; set; } = string.Empty;
    public string Label { get; set; } = string.Empty;
    public double WidthPt { get; set; }
    public double HeightPt { get; set; }
}

public static class CanvasLayoutEngine
{
    private static readonly Lazy<List<CanvasPresetDefinition>> CachedPresets = new(LoadPresets);

    public static IReadOnlyList<CanvasPresetDefinition> GetPresets() => CachedPresets.Value;

    public static CanvasPresetDefinition GetPreset(string? presetId)
    {
        var list = CachedPresets.Value;
        if (!string.IsNullOrWhiteSpace(presetId))
        {
            var found = list.FirstOrDefault(p => string.Equals(p.Id, presetId, StringComparison.OrdinalIgnoreCase));
            if (found != null) return found;
        }
        return list[0];
    }

    public static CanvasRect FindSlot(
        CanvasRect preferred,
        IReadOnlyList<CanvasRect> occupied,
        string? presetId = null,
        double gapPt = 18.0)
    {
        var preset = GetPreset(presetId);
        var width = preset.WidthPt;
        var height = preset.HeightPt;

        var startLeft = Math.Max(12.0, preferred.LeftPt);
        var startTop = Math.Max(12.0, preferred.TopPt);

        // Scan a clean 2-column grid starting from (startLeft, startTop), moving downward row-by-row
        for (var row = 0; row < 40; row++)
        {
            for (var col = 0; col < 2; col++)
            {
                var candidate = new CanvasRect(
                    startLeft + col * (width + gapPt),
                    startTop + row * (height + gapPt),
                    width,
                    height);
                if (!OverlapsAny(candidate, occupied, 4.0))
                {
                    return candidate;
                }
            }
        }

        // Fallback: place cleanly below the lowest occupied rect
        var maxBottom = occupied.Count > 0 ? occupied.Max(o => o.BottomPt) : 0;
        return new CanvasRect(startLeft, maxBottom + gapPt, width, height);
    }

    private static bool OverlapsAny(CanvasRect candidate, IReadOnlyList<CanvasRect> occupied, double paddingPt)
    {
        for (var i = 0; i < occupied.Count; i++)
        {
            if (candidate.Intersects(occupied[i], paddingPt)) return true;
        }
        return false;
    }

    private static List<CanvasPresetDefinition> LoadPresets()
    {
        var asm = Assembly.GetExecutingAssembly();
        using var stream = asm.GetManifestResourceStream("InkCraft.Core.Resources.layout-presets.json");
        if (stream != null)
        {
            using var reader = new StreamReader(stream);
            var root = JObject.Parse(reader.ReadToEnd());
            var arr = (JArray)root["presets"]!;
            return arr.Select(t => new CanvasPresetDefinition
            {
                Id = t["id"]!.ToString(),
                Label = t["label"]!.ToString(),
                WidthPt = t["widthPt"]!.Value<double>(),
                HeightPt = t["heightPt"]!.Value<double>()
            }).ToList();
        }

        return new List<CanvasPresetDefinition>
        {
            new() { Id = "standard_report", Label = "标准报告 (480×300)", WidthPt = 480, HeightPt = 300 },
            new() { Id = "ppt_widescreen", Label = "PPT 16:9 宽屏 (560×315)", WidthPt = 560, HeightPt = 315 },
            new() { Id = "word_a4_half", Label = "Word A4 双栏 (360×240)", WidthPt = 360, HeightPt = 240 },
            new() { Id = "dashboard_card", Label = "仪表板紧凑卡 (440×272)", WidthPt = 440, HeightPt = 272 }
        };
    }
}
