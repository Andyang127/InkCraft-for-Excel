using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using InkCraft.Core.Copy;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Wizard;

public sealed class SelectionProfile
{
    public bool HasSelection { get; set; }
    public int TotalRows { get; set; }
    public int TotalCols { get; set; }
    public int NumericCols { get; set; }
    public string Address { get; set; } = string.Empty;

    public string FormatSummary()
    {
        if (!HasSelection || TotalRows <= 0 || TotalCols <= 0)
        {
            return "当前未选中有效数据区域 — 可先浏览图表结构，或点击「插入标准示例数据」立即体验。";
        }
        var addrPart = string.IsNullOrWhiteSpace(Address) ? string.Empty : $" {Address.Replace("$", "")}";
        return $"当前选区{addrPart}：{TotalRows} 行 × {TotalCols} 列（含 {NumericCols} 列数值）— 已自动标出维度兼容图表。";
    }
}

public sealed class SelectionMatchResult
{
    public bool IsCompatible { get; set; }
    public string BadgeText { get; set; } = string.Empty;
    public string DetailHint { get; set; } = string.Empty;
}

public sealed class ChartRecommendation
{
    public string Key { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public List<string> Aliases { get; } = new();
    public string Tier { get; set; } = string.Empty;
    public string Summary { get; set; } = string.Empty;
    public string RequiredColumnsHint { get; set; } = string.Empty;
    public int MinCols { get; set; } = 2;
    public int MinNumericCols { get; set; } = 1;
    public bool CanCreateDirectly { get; set; }
    public string ActionHint { get; set; } = string.Empty;
    public List<List<object>> SampleTable { get; } = new();

    public string DisplayAliasesText => Aliases.Count > 0 ? string.Join(" · ", Aliases) : string.Empty;
}

public sealed class DecisionBranch
{
    public string Condition { get; set; } = string.Empty;
    public List<ChartRecommendation> Charts { get; } = new();
}

public sealed class DecisionGoal
{
    public string Id { get; set; } = string.Empty;
    public string Label { get; set; } = string.Empty;
    public List<DecisionBranch> Branches { get; } = new();
}

public static class DecisionTreeEngine
{
    private const string ResourceName = "InkCraft.Core.Resources.decision-tree.json";

    private static readonly HashSet<string> DirectChartKeys = new(StringComparer.OrdinalIgnoreCase)
    {
        "pareto", "spc", "histogram", "boxplot",
        "gantt", "dumbbell", "tornado", "quadrant", "lollipop",
        "slope", "step", "bullet", "gauge", "mekko", "waffle", "rose", "panel"
    };

    private static readonly Lazy<IReadOnlyList<DecisionGoal>> CachedGoals = new(LoadEmbeddedGoals);
    private static readonly Lazy<IReadOnlyList<ChartRecommendation>> CachedAllUniqueCharts = new(BuildAllUniqueCharts);

    public static IReadOnlyList<DecisionGoal> GetGoals() => CachedGoals.Value;
    public static IReadOnlyList<ChartRecommendation> GetAllCharts() => CachedAllUniqueCharts.Value;

    public static IReadOnlyList<ChartRecommendation> Recommend(string goalId, int branchIndex)
    {
        if (string.IsNullOrWhiteSpace(goalId) || branchIndex < 0)
        {
            return Array.Empty<ChartRecommendation>();
        }

        var goal = CachedGoals.Value.FirstOrDefault(
            g => string.Equals(g.Id, goalId.Trim(), StringComparison.OrdinalIgnoreCase));
        if (goal == null || branchIndex >= goal.Branches.Count)
        {
            return Array.Empty<ChartRecommendation>();
        }

        return goal.Branches[branchIndex].Charts;
    }

    public static IReadOnlyList<ChartRecommendation> Search(string? query)
    {
        var q = (query ?? string.Empty).Trim();
        if (string.IsNullOrEmpty(q)) return CachedAllUniqueCharts.Value;

        return CachedAllUniqueCharts.Value
            .Where(c =>
                c.Key.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0 ||
                c.Name.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0 ||
                c.Summary.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0 ||
                c.RequiredColumnsHint.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0 ||
                c.Aliases.Any(a => a.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0))
            .ToList();
    }

    public static SelectionMatchResult EvaluateSelectionMatch(string chartKey, SelectionProfile? profile)
    {
        if (profile == null || !profile.HasSelection || profile.TotalRows <= 0 || profile.TotalCols <= 0)
        {
            return new SelectionMatchResult
            {
                IsCompatible = false,
                BadgeText = "待选数据",
                DetailHint = "请先在工作表选中数据区域，或点击「插入标准示例数据」。"
            };
        }

        var term = TerminologyRegistry.GetChartTerm(chartKey);
        var minCols = term?.MinCols ?? 2;
        var minNumeric = term?.MinNumericCols ?? 1;
        var minRows = chartKey.Equals("gauge", StringComparison.OrdinalIgnoreCase) ||
                      chartKey.Equals("waffle", StringComparison.OrdinalIgnoreCase)
            ? 1
            : 2;

        if (profile.TotalCols >= minCols && profile.NumericCols >= minNumeric && profile.TotalRows >= minRows)
        {
            return new SelectionMatchResult
            {
                IsCompatible = true,
                BadgeText = "选区已匹配",
                DetailHint = $"当前选区（{profile.TotalCols} 列，{profile.NumericCols} 数值列）符合该图表结构，可直接一键生成。"
            };
        }

        return new SelectionMatchResult
        {
            IsCompatible = false,
            BadgeText = $"需 ≥{minCols} 列",
            DetailHint = $"该图表需要至少 {minCols} 列（含 {minNumeric} 列数值），当前选区为 {profile.TotalCols} 列（{profile.NumericCols} 数值列）。"
        };
    }

    public static bool IsDirectChart(string key) =>
        !string.IsNullOrWhiteSpace(key) && DirectChartKeys.Contains(key.Trim());

    public static string GetRequiredColumnsHint(string key)
    {
        var term = TerminologyRegistry.GetChartTerm(key);
        if (term != null && !string.IsNullOrWhiteSpace(term.RequiredColumns)) return term.RequiredColumns;
        return "请选中包含表头的连续数据区域（类别列 + 数值列）";
    }

    private static ChartRecommendation BuildRecommendation(string key, string fallbackName, string fallbackTier)
    {
        var term = TerminologyRegistry.GetChartTerm(key);
        var canCreate = IsDirectChart(key);
        var rec = new ChartRecommendation
        {
            Key = key,
            Name = term?.CanonicalName ?? fallbackName,
            Tier = term?.Tier ?? fallbackTier,
            Summary = term?.Summary ?? string.Empty,
            RequiredColumnsHint = GetRequiredColumnsHint(key),
            MinCols = term?.MinCols ?? 2,
            MinNumericCols = term?.MinNumericCols ?? 1,
            CanCreateDirectly = canCreate,
            ActionHint = canCreate
                ? "选中符合结构的数据后点击「基于当前选区生成」，或先点击「插入标准示例数据」预览效果。"
                : "请通过表格「插入 → 图表」创建原生图表，再使用墨语「原生增强 / 样式提纯」快速优化。"
        };
        if (term != null)
        {
            rec.Aliases.AddRange(term.Aliases);
            foreach (var row in term.SampleTable) rec.SampleTable.Add(new List<object>(row));
        }
        return rec;
    }

    private static IReadOnlyList<ChartRecommendation> BuildAllUniqueCharts()
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var list = new List<ChartRecommendation>();
        foreach (var term in TerminologyRegistry.GetAllCharts())
        {
            if (seen.Add(term.Key))
            {
                list.Add(BuildRecommendation(term.Key, term.CanonicalName, term.Tier));
            }
        }
        foreach (var g in CachedGoals.Value)
        {
            foreach (var b in g.Branches)
            {
                foreach (var c in b.Charts)
                {
                    if (seen.Add(c.Key)) list.Add(c);
                }
            }
        }
        return list;
    }

    private static IReadOnlyList<DecisionGoal> LoadEmbeddedGoals()
    {
        var asm = typeof(DecisionTreeEngine).Assembly;
        using var stream = asm.GetManifestResourceStream(ResourceName)
            ?? throw new InvalidOperationException($"Missing embedded resource: {ResourceName}");
        using var reader = new StreamReader(stream);
        var root = JObject.Parse(reader.ReadToEnd());

        var goals = new List<DecisionGoal>();
        var rawGoals = root["goals"] as JArray;
        if (rawGoals == null) return goals;

        foreach (var gToken in rawGoals)
        {
            var goal = new DecisionGoal
            {
                Id = gToken["id"]?.ToString() ?? string.Empty,
                Label = gToken["label"]?.ToString() ?? string.Empty
            };

            if (gToken["branches"] is JArray rawBranches)
            {
                foreach (var bToken in rawBranches)
                {
                    var branch = new DecisionBranch
                    {
                        Condition = bToken["condition"]?.ToString() ?? string.Empty
                    };

                    if (bToken["charts"] is JArray rawCharts)
                    {
                        foreach (var cToken in rawCharts)
                        {
                            var key = cToken["key"]?.ToString() ?? string.Empty;
                            var fallbackName = cToken["name"]?.ToString() ?? key;
                            var fallbackTier = cToken["tier"]?.ToString() ?? "native";
                            branch.Charts.Add(BuildRecommendation(key, fallbackName, fallbackTier));
                        }
                    }

                    goal.Branches.Add(branch);
                }
            }

            goals.Add(goal);
        }

        return goals;
    }
}
