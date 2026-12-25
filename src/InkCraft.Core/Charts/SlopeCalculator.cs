using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class SlopeItemInput
{
    public string Name { get; set; } = string.Empty;
    public double StartValue { get; set; }
    public double EndValue { get; set; }
}

public sealed class SlopeItemRow
{
    public string Name { get; set; } = string.Empty;
    public double StartValue { get; set; }
    public double EndValue { get; set; }
    public double Delta { get; set; }
    public string Direction { get; set; } = "flat";
    public double? PercentChange { get; set; }
}

public sealed class SlopePlan
{
    public double MinValue { get; set; }
    public double MaxValue { get; set; }
    public bool HasSemanticColors { get; set; } = true;
    public List<SlopeItemRow> Items { get; } = new();
}

public static class SlopeCalculator
{
    private const double FlatEpsilon = 1e-12;

    public static ChartCalculationResult<SlopePlan> Calculate(IReadOnlyList<SlopeItemInput>? items)
    {
        if (items == null || items.Count == 0)
        {
            return ChartCalculationResult<SlopePlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "坡度图至少需要 1 项有效对比数据（类别 + 期初值 + 期末值）。");
        }

        var minV = double.PositiveInfinity;
        var maxV = double.NegativeInfinity;
        var plan = new SlopePlan { HasSemanticColors = true };
        var roles = new List<SeriesRoleEntry>();

        for (var i = 0; i < items.Count; i++)
        {
            var start = items[i].StartValue;
            var end = items[i].EndValue;
            if (double.IsNaN(start) || double.IsInfinity(start) || double.IsNaN(end) || double.IsInfinity(end))
            {
                return ChartCalculationResult<SlopePlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"坡度图第 {i + 1} 项包含非法数值。");
            }

            if (start < minV) minV = start;
            if (end < minV) minV = end;
            if (start > maxV) maxV = start;
            if (end > maxV) maxV = end;

            var delta = end - start;
            string direction;
            string role;
            if (Math.Abs(delta) <= FlatEpsilon)
            {
                delta = 0.0;
                direction = "flat";
                role = "referenceLine";
            }
            else if (delta > 0)
            {
                direction = "up";
                role = "primary";
            }
            else
            {
                direction = "down";
                role = "accent";
            }

            double? pct = Math.Abs(start) > FlatEpsilon ? delta / Math.Abs(start) : null;
            plan.Items.Add(new SlopeItemRow
            {
                Name = string.IsNullOrWhiteSpace(items[i].Name) ? $"项目{i + 1}" : items[i].Name.Trim(),
                StartValue = start,
                EndValue = end,
                Delta = delta,
                Direction = direction,
                PercentChange = pct
            });
            roles.Add(new SeriesRoleEntry { Index = i + 1, Role = role });
        }

        plan.MinValue = minV;
        plan.MaxValue = maxV;
        return ChartCalculationResult<SlopePlan>.Ok(plan, roles);
    }
}
