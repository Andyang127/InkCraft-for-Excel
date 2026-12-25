using System;
using System.Collections.Generic;
using System.Linq;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class ParetoItemInput
{
    public string Category { get; set; } = string.Empty;
    public double Value { get; set; }
}

public sealed class ParetoBarItem
{
    public string Category { get; set; } = string.Empty;
    public double Value { get; set; }
    public double CumulativeRatio { get; set; }
    public bool IsOthers { get; set; }
}

public sealed class ParetoPlan
{
    public double Total { get; set; }
    public double ReferenceThreshold { get; set; } = 0.8;
    public List<ParetoBarItem> Items { get; } = new();
}

public static class ParetoCalculator
{
    private static readonly HashSet<string> OthersTokens = new(StringComparer.OrdinalIgnoreCase)
    {
        "其他", "其它", "others"
    };

    public static ChartCalculationResult<ParetoPlan> Calculate(IReadOnlyList<ParetoItemInput>? items)
    {
        if (items == null || items.Count == 0)
        {
            return ChartCalculationResult<ParetoPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "排列图至少需要 1 条有效分类数据。");
        }

        var merged = new Dictionary<string, (string Display, double Sum, int FirstIndex)>(StringComparer.OrdinalIgnoreCase);
        double othersSum = 0.0;
        var hasOthers = false;

        for (var i = 0; i < items.Count; i++)
        {
            var rawVal = items[i].Value;
            if (double.IsNaN(rawVal) || double.IsInfinity(rawVal) || rawVal < 0.0)
            {
                return ChartCalculationResult<ParetoPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"排列图数值列存在非法或负值（第 {i + 1} 项：{rawVal}），要求全部为非负数。");
            }

            var trimmed = (items[i].Category ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(trimmed)) trimmed = $"分类{i + 1}";

            if (OthersTokens.Contains(trimmed))
            {
                othersSum += rawVal;
                hasOthers = true;
                continue;
            }

            var key = trimmed.ToLowerInvariant();
            if (merged.TryGetValue(key, out var existing))
            {
                merged[key] = (existing.Display, existing.Sum + rawVal, existing.FirstIndex);
            }
            else
            {
                merged[key] = (trimmed, rawVal, i);
            }
        }

        var ordered = merged.Values
            .OrderByDescending(x => x.Sum)
            .ThenBy(x => x.FirstIndex)
            .ToList();

        var total = ordered.Sum(x => x.Sum) + (hasOthers ? othersSum : 0.0);
        if (total <= 0.0)
        {
            return ChartCalculationResult<ParetoPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "排列图数值总和为 0，无法计算累计占比。");
        }

        var plan = new ParetoPlan { Total = total, ReferenceThreshold = 0.8 };
        double running = 0.0;
        foreach (var entry in ordered)
        {
            running += entry.Sum;
            plan.Items.Add(new ParetoBarItem
            {
                Category = entry.Display,
                Value = entry.Sum,
                CumulativeRatio = running / total,
                IsOthers = false
            });
        }

        if (hasOthers)
        {
            running += othersSum;
            plan.Items.Add(new ParetoBarItem
            {
                Category = "其他",
                Value = othersSum,
                CumulativeRatio = running / total,
                IsOthers = true
            });
        }

        var roles = new[]
        {
            new SeriesRoleEntry { Index = 1, Role = "primary" },
            new SeriesRoleEntry { Index = 2, Role = "accent" },
            new SeriesRoleEntry { Index = 3, Role = "referenceLine" }
        };

        return ChartCalculationResult<ParetoPlan>.Ok(plan, roles);
    }
}
