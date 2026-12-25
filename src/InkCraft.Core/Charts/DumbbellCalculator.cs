using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class DumbbellItemInput
{
    public string Name { get; set; } = string.Empty;
    public double PreValue { get; set; }
    public double PostValue { get; set; }
}

public sealed class DumbbellItemRow
{
    public string Name { get; set; } = string.Empty;
    public double YPosition { get; set; }
    public double PreValue { get; set; }
    public double PostValue { get; set; }
    public double PositiveDelta { get; set; }
    public double NegativeDelta { get; set; }
}

public sealed class DumbbellPlan
{
    public double MinValue { get; set; }
    public double MaxValue { get; set; }
    public double LabelAnchorX { get; set; }
    public List<DumbbellItemRow> Items { get; } = new();
}

public static class DumbbellCalculator
{
    public static ChartCalculationResult<DumbbellPlan> Calculate(IReadOnlyList<DumbbellItemInput>? items)
    {
        if (items == null || items.Count == 0)
        {
            return ChartCalculationResult<DumbbellPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "哑铃图至少需要 1 项有效对比数据。");
        }

        double minV = double.PositiveInfinity;
        double maxV = double.NegativeInfinity;

        for (var i = 0; i < items.Count; i++)
        {
            var pre = items[i].PreValue;
            var post = items[i].PostValue;
            if (double.IsNaN(pre) || double.IsInfinity(pre) || double.IsNaN(post) || double.IsInfinity(post))
            {
                return ChartCalculationResult<DumbbellPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"哑铃图第 {i + 1} 项包含非法数值。");
            }
            if (pre < minV) minV = pre;
            if (post < minV) minV = post;
            if (pre > maxV) maxV = pre;
            if (post > maxV) maxV = post;
        }

        var span = maxV - minV;
        var pad = span > 0 ? Math.Max(span * 0.12, 1.0) : Math.Max(Math.Abs(minV) * 0.1, 1.0);
        var plan = new DumbbellPlan
        {
            MinValue = minV,
            MaxValue = maxV,
            LabelAnchorX = minV - pad
        };

        for (var i = 0; i < items.Count; i++)
        {
            var pre = items[i].PreValue;
            var post = items[i].PostValue;
            plan.Items.Add(new DumbbellItemRow
            {
                Name = string.IsNullOrWhiteSpace(items[i].Name) ? $"项目{i + 1}" : items[i].Name.Trim(),
                YPosition = items.Count - i,
                PreValue = pre,
                PostValue = post,
                PositiveDelta = Math.Max(0.0, post - pre),
                NegativeDelta = Math.Max(0.0, pre - post)
            });
        }

        var roles = new[]
        {
            new SeriesRoleEntry { Index = 1, Role = "primary" },
            new SeriesRoleEntry { Index = 2, Role = "accent" },
            new SeriesRoleEntry { Index = 3, Role = "labelHelper" }
        };

        return ChartCalculationResult<DumbbellPlan>.Ok(plan, roles);
    }
}
