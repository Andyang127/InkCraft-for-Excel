using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class LollipopItemInput
{
    public string Category { get; set; } = string.Empty;
    public double Value { get; set; }
}

public sealed class LollipopItemRow
{
    public string Category { get; set; } = string.Empty;
    public double XIndex { get; set; }
    public double Value { get; set; }
    public double MinusStemError { get; set; }
    public double PlusStemError { get; set; }
}

public sealed class LollipopPlan
{
    public double MinValue { get; set; }
    public double MaxValue { get; set; }
    public List<LollipopItemRow> Items { get; } = new();
}

public static class LollipopCalculator
{
    public static ChartCalculationResult<LollipopPlan> Calculate(IReadOnlyList<LollipopItemInput>? items)
    {
        if (items == null || items.Count == 0)
        {
            return ChartCalculationResult<LollipopPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "棒棒糖图至少需要 1 项有效分类数据。");
        }

        double minV = 0.0;
        double maxV = 0.0;
        var plan = new LollipopPlan();

        for (var i = 0; i < items.Count; i++)
        {
            var v = items[i].Value;
            if (double.IsNaN(v) || double.IsInfinity(v))
            {
                return ChartCalculationResult<LollipopPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"棒棒糖图第 {i + 1} 项含非法数值。");
            }
            if (v < minV) minV = v;
            if (v > maxV) maxV = v;

            plan.Items.Add(new LollipopItemRow
            {
                Category = string.IsNullOrWhiteSpace(items[i].Category) ? $"项{i + 1}" : items[i].Category.Trim(),
                XIndex = i + 1,
                Value = v,
                MinusStemError = v > 0.0 ? v : 0.0,
                PlusStemError = v < 0.0 ? -v : 0.0
            });
        }

        plan.MinValue = minV;
        plan.MaxValue = maxV;

        var roles = new[]
        {
            new SeriesRoleEntry { Index = 1, Role = "primary" },
            new SeriesRoleEntry { Index = 2, Role = "labelHelper" }
        };

        return ChartCalculationResult<LollipopPlan>.Ok(plan, roles);
    }
}
