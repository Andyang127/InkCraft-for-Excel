using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class BulletItemInput
{
    public string Name { get; set; } = string.Empty;
    public double Actual { get; set; }
    public double Target { get; set; }
    public double Poor { get; set; }
    public double Medium { get; set; }
    public double Good { get; set; }
}

public sealed class BulletRowPlan
{
    public string Name { get; set; } = string.Empty;
    public double Actual { get; set; }
    public double Target { get; set; }
    public double Band1Width { get; set; }
    public double Band2Width { get; set; }
    public double Band3Width { get; set; }
}

public sealed class BulletPlan
{
    public double AxisMax { get; set; }
    public List<BulletRowPlan> Rows { get; } = new();
}

public static class BulletCalculator
{
    public static ChartCalculationResult<BulletPlan> Calculate(IReadOnlyList<BulletItemInput> items)
    {
        if (items == null || items.Count == 0 || items.Count > 20)
        {
            return ChartCalculationResult<BulletPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "子弹图需要 1 至 20 行有效 KPI 数据。");
        }

        var plan = new BulletPlan();
        double maxVal = 0.0;

        foreach (var item in items)
        {
            if (!IsFinite(item.Actual) || !IsFinite(item.Target) || !IsFinite(item.Poor) ||
                !IsFinite(item.Medium) || !IsFinite(item.Good))
            {
                return ChartCalculationResult<BulletPlan>.Fail(ErrorCodes.InvalidNumericOrDomainValue, $"KPI「{item.Name}」含非法数值。");
            }

            if (item.Poor < 0 || item.Medium <= item.Poor || item.Good <= item.Medium || item.Actual < 0 || item.Target < 0)
            {
                return ChartCalculationResult<BulletPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"KPI「{item.Name}」阈值必须非负且严格递增（差 < 中 < 优）。");
            }

            plan.Rows.Add(new BulletRowPlan
            {
                Name = item.Name,
                Actual = item.Actual,
                Target = item.Target,
                Band1Width = item.Poor,
                Band2Width = item.Medium - item.Poor,
                Band3Width = item.Good - item.Medium
            });

            maxVal = Math.Max(maxVal, Math.Max(item.Good, Math.Max(item.Actual, item.Target)));
        }

        plan.AxisMax = maxVal;
        var roles = new List<SeriesRoleEntry>
        {
            new() { Index = 1, Role = "thresholdBand" },
            new() { Index = 2, Role = "thresholdBand" },
            new() { Index = 3, Role = "thresholdBand" },
            new() { Index = 4, Role = "primary" },
            new() { Index = 5, Role = "referenceLine" }
        };

        return ChartCalculationResult<BulletPlan>.Ok(plan, roles);
    }

    private static bool IsFinite(double v) => !double.IsNaN(v) && !double.IsInfinity(v);
}
