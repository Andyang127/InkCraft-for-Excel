using System;
using System.Collections.Generic;
using System.Linq;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public enum QuartileMode
{
    Inclusive,
    Exclusive
}

public sealed class BoxplotGroupInput
{
    public string Name { get; set; } = string.Empty;
    public IReadOnlyList<double> Values { get; set; } = Array.Empty<double>();
}

public sealed class BoxplotOptions
{
    public QuartileMode QuartileMode { get; set; } = QuartileMode.Inclusive;
}

public sealed class BoxplotGroupSummary
{
    public string Name { get; set; } = string.Empty;
    public double Q1 { get; set; }
    public double Median { get; set; }
    public double Q3 { get; set; }
    public double Mean { get; set; }
    public double Iqr { get; set; }
    public double WhiskerLow { get; set; }
    public double WhiskerHigh { get; set; }
    public double BaseSpacer { get; set; }
    public double LowerBoxHeight => Median - Q1;
    public double UpperBoxHeight => Q3 - Median;
    public double LowerWhiskerError => Q1 - WhiskerLow;
    public double UpperWhiskerError => WhiskerHigh - Q3;
    public List<double> Outliers { get; } = new();
}

public sealed class BoxplotPlan
{
    public QuartileMode QuartileMode { get; set; }
    public double BaselineOffset { get; set; }
    public List<BoxplotGroupSummary> Groups { get; } = new();
}

public static class BoxplotCalculator
{
    public static ChartCalculationResult<BoxplotPlan> Calculate(
        IReadOnlyList<BoxplotGroupInput> groups,
        BoxplotOptions? options = null)
    {
        options ??= new BoxplotOptions();
        if (groups == null || groups.Count == 0)
        {
            return ChartCalculationResult<BoxplotPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "箱形图至少需要 1 个有效数据分组。");
        }

        var minRequired = options.QuartileMode == QuartileMode.Exclusive ? 3 : 2;
        var plan = new BoxplotPlan { QuartileMode = options.QuartileMode };

        foreach (var g in groups)
        {
            if (g.Values == null || g.Values.Count < minRequired)
            {
                var modeLabel = options.QuartileMode == QuartileMode.Exclusive ? "QUARTILE.EXC (n >= 3)" : "QUARTILE.INC (n >= 2)";
                return ChartCalculationResult<BoxplotPlan>.Fail(
                    ErrorCodes.InsufficientSampleOrStat,
                    $"分组「{g.Name}」样本量不足，{modeLabel} 要求每组至少 {minRequired} 个有效数值。");
            }

            foreach (var v in g.Values)
            {
                if (double.IsNaN(v) || double.IsInfinity(v))
                {
                    return ChartCalculationResult<BoxplotPlan>.Fail(
                        ErrorCodes.InvalidNumericOrDomainValue,
                        $"分组「{g.Name}」包含非有限数值。");
                }
            }

            var sorted = g.Values.OrderBy(x => x).ToArray();
            var q1 = ComputeQuartile(sorted, 0.25, options.QuartileMode);
            var median = ComputeQuartile(sorted, 0.50, options.QuartileMode);
            var q3 = ComputeQuartile(sorted, 0.75, options.QuartileMode);
            var iqr = q3 - q1;
            var lowFence = q1 - 1.5 * iqr;
            var highFence = q3 + 1.5 * iqr;

            var outliers = new List<double>();
            double? whiskerLow = null;
            double? whiskerHigh = null;

            foreach (var v in sorted)
            {
                if (v < lowFence || v > highFence)
                {
                    outliers.Add(v);
                }
                else
                {
                    whiskerLow ??= v;
                    whiskerHigh = v;
                }
            }

            var summary = new BoxplotGroupSummary
            {
                Name = g.Name,
                Q1 = q1,
                Median = median,
                Q3 = q3,
                Mean = sorted.Average(),
                Iqr = iqr,
                WhiskerLow = whiskerLow ?? q1,
                WhiskerHigh = whiskerHigh ?? q3
            };
            summary.Outliers.AddRange(outliers);
            plan.Groups.Add(summary);
        }

        var warnings = new List<ChartWarning>();
        var hasOutliers = plan.Groups.Any(g => g.Outliers.Count > 0);
        var minQ1 = plan.Groups.Min(g => g.Q1);
        var minWhisker = plan.Groups.Min(g => g.WhiskerLow);
        if (minQ1 < 0)
        {
            plan.BaselineOffset = Math.Floor(Math.Min(minQ1, minWhisker) - 1.0);
            warnings.Add(new ChartWarning
            {
                Code = ErrorCodes.BoundaryDegradationWarning,
                Message = $"存在负值下四分位数（Q1 < 0），已自动启用统一基线偏移（BaselineOffset = {plan.BaselineOffset}）确保箱体对齐不跨 0 轴错位。"
            });
        }
        else
        {
            plan.BaselineOffset = 0.0;
        }

        foreach (var g in plan.Groups)
        {
            g.BaseSpacer = g.Q1 - plan.BaselineOffset;
        }

        var roles = new List<SeriesRoleEntry>
        {
            new() { Index = 1, Role = "transparentSpacer" },
            new() { Index = 2, Role = "primary" },
            new() { Index = 3, Role = "primary" },
            new() { Index = 4, Role = "accent" }
        };
        if (hasOutliers)
        {
            roles.Add(new SeriesRoleEntry { Index = 5, Role = "outlier" });
        }

        return ChartCalculationResult<BoxplotPlan>.Ok(plan, roles, warnings);
    }

    private static double ComputeQuartile(double[] sorted, double p, QuartileMode mode)
    {
        var n = sorted.Length;
        var pos = mode == QuartileMode.Exclusive
            ? p * (n + 1) - 1.0
            : p * (n - 1);

        var lo = (int)Math.Floor(pos);
        var hi = (int)Math.Ceiling(pos);
        var frac = pos - lo;
        return sorted[lo] + frac * (sorted[hi] - sorted[lo]);
    }
}
