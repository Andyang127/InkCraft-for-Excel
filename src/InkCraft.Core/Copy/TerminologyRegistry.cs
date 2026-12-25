using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Copy;

public sealed class ControlCopyEntry
{
    public string Id { get; set; } = string.Empty;
    public string Label { get; set; } = string.Empty;
    public string ScreenTip { get; set; } = string.Empty;
    public string SuperTip { get; set; } = string.Empty;
}

public sealed class ChartTermEntry
{
    public string Key { get; set; } = string.Empty;
    public string CanonicalName { get; set; } = string.Empty;
    public string RibbonLabel { get; set; } = string.Empty;
    public List<string> Aliases { get; } = new();
    public string Tier { get; set; } = "derived";
    public int MinCols { get; set; } = 2;
    public int MinNumericCols { get; set; } = 1;
    public string Summary { get; set; } = string.Empty;
    public string RequiredColumns { get; set; } = string.Empty;
    public List<List<object>> SampleTable { get; } = new();

    public string DisplayTitleWithAliases =>
        Aliases.Count > 0 ? $"{CanonicalName}（{string.Join(" / ", Aliases.Take(2))}）" : CanonicalName;
}

public static class TerminologyRegistry
{
    private const string ResourceName = "InkCraft.Core.Resources.terminology-glossary.json";

    private sealed class GlossaryData
    {
        public List<string> ForbiddenWords { get; } = new();
        public Dictionary<string, string> Groups { get; } = new(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, ControlCopyEntry> Controls { get; } = new(StringComparer.OrdinalIgnoreCase);
        public List<ChartTermEntry> Charts { get; } = new();
        public Dictionary<string, ChartTermEntry> ChartsByKey { get; } = new(StringComparer.OrdinalIgnoreCase);
    }

    private static readonly Lazy<GlossaryData> Data = new(LoadEmbedded);

    public static IReadOnlyList<string> ForbiddenWords => Data.Value.ForbiddenWords;
    public static IReadOnlyList<ChartTermEntry> GetAllCharts() => Data.Value.Charts;

    public static ChartTermEntry? GetChartTerm(string? key) =>
        !string.IsNullOrWhiteSpace(key) && Data.Value.ChartsByKey.TryGetValue(key!.Trim(), out var entry)
            ? entry
            : null;

    public static string GetGroupLabel(string groupId) =>
        Data.Value.Groups.TryGetValue(groupId ?? string.Empty, out var label) ? label : groupId ?? string.Empty;

    public static string GetControlLabel(string controlId) =>
        Data.Value.Controls.TryGetValue(controlId ?? string.Empty, out var c) ? c.Label : controlId ?? string.Empty;

    public static ControlCopyEntry? GetControlCopy(string controlId) =>
        Data.Value.Controls.TryGetValue(controlId ?? string.Empty, out var c) ? c : null;

    private static GlossaryData LoadEmbedded()
    {
        var asm = typeof(TerminologyRegistry).Assembly;
        using var stream = asm.GetManifestResourceStream(ResourceName)
            ?? throw new InvalidOperationException($"Missing embedded resource: {ResourceName}");
        using var reader = new StreamReader(stream);
        var root = JObject.Parse(reader.ReadToEnd());

        var g = new GlossaryData();
        if (root["forbiddenWords"] is JArray fw)
        {
            foreach (var w in fw) g.ForbiddenWords.Add(w.ToString());
        }
        if (root["groups"] is JObject groupsObj)
        {
            foreach (var prop in groupsObj.Properties())
            {
                g.Groups[prop.Name] = prop.Value.ToString();
            }
        }
        if (root["controls"] is JObject controlsObj)
        {
            foreach (var prop in controlsObj.Properties())
            {
                if (prop.Value is JObject co)
                {
                    g.Controls[prop.Name] = new ControlCopyEntry
                    {
                        Id = prop.Name,
                        Label = co["label"]?.ToString() ?? prop.Name,
                        ScreenTip = co["screenTip"]?.ToString() ?? string.Empty,
                        SuperTip = co["superTip"]?.ToString() ?? string.Empty
                    };
                }
            }
        }
        if (root["charts"] is JArray chartsArr)
        {
            foreach (var item in chartsArr.OfType<JObject>())
            {
                var entry = new ChartTermEntry
                {
                    Key = item["key"]?.ToString() ?? string.Empty,
                    CanonicalName = item["canonicalName"]?.ToString() ?? string.Empty,
                    RibbonLabel = item["ribbonLabel"]?.ToString() ?? string.Empty,
                    Tier = item["tier"]?.ToString() ?? "derived",
                    MinCols = item["minCols"]?.Value<int>() ?? 2,
                    MinNumericCols = item["minNumericCols"]?.Value<int>() ?? 1,
                    Summary = item["summary"]?.ToString() ?? string.Empty,
                    RequiredColumns = item["requiredColumns"]?.ToString() ?? string.Empty
                };
                if (item["aliases"] is JArray al)
                {
                    foreach (var a in al) entry.Aliases.Add(a.ToString());
                }
                if (item["sampleTable"] is JArray st)
                {
                    foreach (var rowTok in st.OfType<JArray>())
                    {
                        var row = new List<object>();
                        foreach (var cell in rowTok)
                        {
                            row.Add(cell.Type is JTokenType.Integer or JTokenType.Float
                                ? (object)cell.Value<double>()
                                : cell.ToString());
                        }
                        entry.SampleTable.Add(row);
                    }
                }
                g.Charts.Add(entry);
                if (!string.IsNullOrEmpty(entry.Key)) g.ChartsByKey[entry.Key] = entry;
            }
        }

        return g;
    }
}
