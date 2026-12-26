using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Schemas;

public sealed class VisibleWhenCondition
{
    [JsonProperty("field")]
    public string Field { get; set; } = string.Empty;

    [JsonProperty("equals")]
    public object? EqualsValue { get; set; }
}

public sealed class ChartSchemaField
{
    [JsonProperty("key")]
    public string Key { get; set; } = string.Empty;

    [JsonProperty("title")]
    public string Title { get; set; } = string.Empty;

    [JsonProperty("type")]
    public string Type { get; set; } = "string";

    [JsonProperty("default")]
    public object? DefaultValue { get; set; }

    [JsonProperty("enum")]
    public List<object>? EnumValues { get; set; }

    [JsonProperty("enumLabels")]
    public List<string>? EnumLabels { get; set; }

    [JsonProperty("x-ui-section")]
    public string Section { get; set; } = "params";

    [JsonProperty("x-ui-control")]
    public string Control { get; set; } = "select";

    [JsonProperty("x-ui-exclusiveGroup")]
    public string? ExclusiveGroup { get; set; }

    [JsonProperty("x-ui-visibleWhen")]
    public VisibleWhenCondition? VisibleWhen { get; set; }
}

public sealed class ChartParamSchema
{
    [JsonProperty("schemaVersion")]
    public int SchemaVersion { get; set; } = 1;

    [JsonProperty("chartType")]
    public string ChartType { get; set; } = string.Empty;

    [JsonProperty("title")]
    public string Title { get; set; } = string.Empty;

    [JsonProperty("mappingHint")]
    public string MappingHint { get; set; } = string.Empty;

    [JsonProperty("fields")]
    public List<ChartSchemaField> Fields { get; set; } = new();
}

public static class ChartSchemaCatalog
{
    public const int MaxSafeRows = 10_000;
    public const int MaxSafeSeries = 20;

    private static readonly Lazy<Dictionary<string, ChartParamSchema>> Schemas = new(LoadAllSchemas);
    private static readonly Lazy<JObject> AuditRulesDoc = new(LoadAuditRules);

    public static IReadOnlyCollection<string> AllChartTypes => Schemas.Value.Keys;

    public static ChartParamSchema? GetSchema(string? chartType)
    {
        if (string.IsNullOrWhiteSpace(chartType)) return null;
        return Schemas.Value.TryGetValue(chartType!.Trim(), out var s) ? s : null;
    }

    public static bool HasInteractiveParams(string? chartType)
    {
        var schema = GetSchema(chartType);
        return schema != null && schema.Fields.Any(f => string.Equals(f.Section, "params", StringComparison.OrdinalIgnoreCase));
    }

    public static bool ExceedsPerformanceRedline(int rowCount, int colCount, out string warningPrompt)
    {
        var seriesCount = Math.Max(0, colCount - 1);
        if (rowCount > MaxSafeRows || seriesCount > MaxSafeSeries)
        {
            warningPrompt = $"当前选区规模为 {rowCount:N0} 行 × {colCount} 列，已超出性能安全红线（{MaxSafeRows:N0} 行或 {MaxSafeSeries} 个系列），继续执行可能导致宿主计算耗时较长。是否仍要继续？";
            return true;
        }
        warningPrompt = string.Empty;
        return false;
    }

    public static IReadOnlyList<string> GetPlaceholderTitles()
    {
        var rules = AuditRulesDoc.Value["rules"] as JArray;
        var r1 = rules?.FirstOrDefault(x => string.Equals((string?)x["id"], "rule_1_title_conclusion", StringComparison.Ordinal));
        var arr = r1?["placeholderTitles"] as JArray;
        return arr?.Select(x => (string)x!).ToList() ?? new List<string> { "图表标题", "Chart Title", "标题" };
    }

    public static double GetLargeAxisThreshold()
    {
        var rules = AuditRulesDoc.Value["rules"] as JArray;
        var r5 = rules?.FirstOrDefault(x => string.Equals((string?)x["id"], "rule_5_number_scale", StringComparison.Ordinal));
        return r5?["largeAxisThreshold"]?.Value<double>() ?? 10000.0;
    }

    public static int GetDirectLabelMaxSeries()
    {
        var rules = AuditRulesDoc.Value["rules"] as JArray;
        var r4 = rules?.FirstOrDefault(x => string.Equals((string?)x["id"], "rule_4_direct_label", StringComparison.Ordinal));
        return r4?["maxNonAuxSeries"]?.Value<int>() ?? 3;
    }

    public static bool IsPlaceholderTitle(string? titleText)
    {
        if (string.IsNullOrWhiteSpace(titleText)) return true;
        var trimmed = titleText!.Trim();
        return GetPlaceholderTitles().Any(p => string.Equals(p, trimmed, StringComparison.OrdinalIgnoreCase));
    }

    private static Dictionary<string, ChartParamSchema> LoadAllSchemas()
    {
        var dict = new Dictionary<string, ChartParamSchema>(StringComparer.OrdinalIgnoreCase);
        var asm = Assembly.GetExecutingAssembly();
        const string prefix = "InkCraft.Core.Schemas.";
        foreach (var resName in asm.GetManifestResourceNames())
        {
            if (!resName.StartsWith(prefix, StringComparison.Ordinal) || !resName.EndsWith(".json", StringComparison.OrdinalIgnoreCase))
                continue;
            using var stream = asm.GetManifestResourceStream(resName);
            if (stream == null) continue;
            using var reader = new StreamReader(stream);
            var schema = JsonConvert.DeserializeObject<ChartParamSchema>(reader.ReadToEnd());
            if (schema != null && !string.IsNullOrWhiteSpace(schema.ChartType))
            {
                dict[schema.ChartType] = schema;
            }
        }
        return dict;
    }

    private static JObject LoadAuditRules()
    {
        var asm = Assembly.GetExecutingAssembly();
        using var stream = asm.GetManifestResourceStream("InkCraft.Core.Resources.audit-rules.json");
        if (stream == null) return new JObject();
        using var reader = new StreamReader(stream);
        return JObject.Parse(reader.ReadToEnd());
    }
}
