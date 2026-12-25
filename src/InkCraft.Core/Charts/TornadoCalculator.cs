using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class TornadoItemInput
{
    public string Category { get; set; } = string.Empty;
    public double LeftValue { get; set; }
    public double RightValue { get; set; }
}

public sealed class TornadoItemRow
{
    public string Category { get; set; } = string.Empty;
    public double LeftNegated { get; set; }
    public double RightValue { get; set; }
}

public sealed class TornadoPlan
{
    public double MaxAbsValue { get; set; }
    public string AxisNumberFormat { get; set; } = "0;0;0";
    public List<TornadoItemRow> Items { get; } = new();
}

public static class TornadoCalculator
{
    public static ChartCalculationResult<TornadoPlan> Calculate(IReadOnlyList<TornadoItemInput>? items)
    {
        if (items == null || items.Count == 0)
        {
            return ChartCalculationResult<TornadoPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "旋风图至少需要 1 项有效分类数据。");
        }

        double maxAbs = 0.0;
        var plan = new TornadoPlan();
        for (var i = 0; i < items.Count; i++)
        {
            var left = items[i].LeftValue;
            var right = items[i].RightValue;
            if (double.IsNaN(left) || double.IsInfinity(left) || left < 0.0 ||
                double.IsNaN(right) || double.IsInfinity(right) || right < 0.0)
            {
                return ChartCalculationResult<TornadoPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"旋风图第 {i + 1} 项含非法或负值，左右两侧均须为非负数。");
            }
            if (left > maxAbs) maxAbs = left;
            if (right > maxAbs) maxAbs = right;

            plan.Items.Add(new TornadoItemRow
            {
                Category = string.IsNullOrWhiteSpace(items[i].Category) ? $"分类{i + 1}" : items[i].Category.Trim(),
                LeftNegated = left == 0.0 ? 0.0 : -left,
                RightValue = right
            });
        }

        if (maxAbs <= 0.0)
        {
            return ChartCalculationResult<TornadoPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "旋风图所有数值均为 0，无法绘制对比条形。");
        }

        plan.MaxAbsValue = maxAbs;
        var roles = new[]
        {
            new SeriesRoleEntry { Index = 1, Role = "primary" },
            new SeriesRoleEntry { Index = 2, Role = "accent" }
        };

        return ChartCalculationResult<TornadoPlan>.Ok(plan, roles);
    }
}
