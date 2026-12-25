using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Wizard;

public sealed class ChartRecommendation
{
    public string Key { get; set; } = string.Empty;
    public string Name { get; set; } = string.Empty;
    public string Tier { get; set; } = string.Empty;
    public string RequiredColumnsHint { get; set; } = string.Empty;
    public bool CanCreateDirectly { get; set; }
    public string ActionHint { get; set; } = string.Empty;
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

    private static readonly Dictionary<string, string> ColumnHints = new(StringComparer.OrdinalIgnoreCase)
    {
        ["pareto"] = "2列：原因类别 + 频次/金额（自动降序与累计占比）",
        ["spc"] = "1–2列：可选批次/时间标签 + 连续观测值（I-MR / 3σ 越界标记）",
        ["histogram"] = "1列：连续数值样本（支持 Freedman-Diaconis / Sturges / Scott / 固定箱数）",
        ["boxplot"] = "多列（每列一组）或 2列（分组+数值），自动计算四分位与离群点",
        ["gantt"] = "3列：任务名称 + 开始日期/序数 + 持续天数（自动倒序排列）",
        ["dumbbell"] = "3列：对比项 + 期初值 + 期末值（含正负变化连线）",
        ["tornado"] = "3列：对比项 + 左侧数值 + 右侧数值（对称镜像展示）",
        ["quadrant"] = "3列：点标签 + X 轴指标 + Y 轴指标（默认均值十字线）",
        ["lollipop"] = "2列：类别名称 + 数值（细杆 + 圆点，零基线锚定）",
        ["slope"] = "3列：类别名称 + 期初值 + 期末值（上升/下降/持平语义配色）",
        ["step"] = "2列：有序 X（时间/档位）+ 阶梯数值 Y（支持先平后跳 hv / 先跳后平 vh）",
        ["bullet"] = "4–6列：指标名 + 实际值 + 目标值 + 差/中/优背景阈值",
        ["gauge"] = "单值单元格（0%–100% 达成率）或 1行（指标名 + 达成率）",
        ["mekko"] = "3列：类别 + 宽度权重（如市场规模）+ 高度指标（如利润率/份额）",
        ["waffle"] = "单值百分比（0%–100%）或 1行（名称 + 占比），生成 10×10 条件格式网格",
        ["rose"] = "2列：周期标签（如 1–12月）+ 指标值（面积正比平方根半径映射）",
        ["panel"] = "宽表（首列为公共 X，其余各列为独立子图）自动锁定全局统一坐标轴",
        ["column"] = "2列及以上：类别 + 数值（建议 ≤ 8 项，原生插入后可用墨语 Y 轴归零/去噪）",
        ["bar"] = "2列及以上：长类别名 + 数值（原生插入后可用墨语「条形图倒序」）",
        ["radar"] = "首列维度名称 + 1–3列对比方案打分（建议 5–8 个维度）",
        ["line"] = "首列时间/有序轴 + 1–5列趋势指标（过多系列建议改用面板图）",
        ["area"] = "首列时间 + 多列构成数值（原生堆积面积图）",
        ["stock"] = "日期 + 开盘/最高/最低/收盘（原生股价图）",
        ["pie"] = "2列：类别 + 正数值（建议 ≤ 5 项，否则改用条形图/排列图）",
        ["treemap"] = "多级分类列 + 叶子数值列（Excel 2016+ 原生树状图）",
        ["sunburst"] = "多级分类列 + 叶子数值列（Excel 2016+ 原生旭日图）",
        ["waterfall"] = "2列：科目/阶段 + 正负变动额（Excel 2016+ 原生瀑布图）",
        ["funnel"] = "2列：转化环节 + 留存人数/比例（原生漏斗图）",
        ["scatter"] = "2列数值：X 指标 + Y 指标（可配合墨语「趋势线/误差线」）",
        ["bubble"] = "3列数值：X 指标 + Y 指标 + 气泡面积指标",
        ["surface"] = "二维数值矩阵（行标题 × 列标题 × 高度值）",
        ["map"] = "2列：省/市/国家名称 + 指标值（原生着色地图）",
        ["3d_maps"] = "经度 + 纬度 + 指标值（Excel 三维地图）"
    };

    private static readonly Lazy<IReadOnlyList<DecisionGoal>> CachedGoals = new(LoadEmbeddedGoals);

    public static IReadOnlyList<DecisionGoal> GetGoals() => CachedGoals.Value;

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

    public static bool IsDirectChart(string key) =>
        !string.IsNullOrWhiteSpace(key) && DirectChartKeys.Contains(key.Trim());

    public static string GetRequiredColumnsHint(string key) =>
        !string.IsNullOrWhiteSpace(key) && ColumnHints.TryGetValue(key.Trim(), out var hint)
            ? hint
            : "请选中包含表头的连续数据区域（类别列 + 数值列）";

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
                            var canCreate = IsDirectChart(key);
                            branch.Charts.Add(new ChartRecommendation
                            {
                                Key = key,
                                Name = cToken["name"]?.ToString() ?? key,
                                Tier = cToken["tier"]?.ToString() ?? "native",
                                RequiredColumnsHint = GetRequiredColumnsHint(key),
                                CanCreateDirectly = canCreate,
                                ActionHint = canCreate
                                    ? "选中符合列结构的数据后点击「一键生成」即可直接绘制"
                                    : "请使用表格「插入 → 图表」创建原生图表，再点击墨语「原生增强 / 一键去噪」"
                            });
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
