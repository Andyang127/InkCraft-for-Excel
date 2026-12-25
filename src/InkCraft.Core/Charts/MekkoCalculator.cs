using System;
using System.Collections.Generic;
using System.Linq;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class MekkoItemInput
{
    public string Name { get; set; } = string.Empty;
    public double Width { get; set; }
    public double Height { get; set; }
}

public sealed class MekkoCategoryAllocation
{
    public string Name { get; set; } = string.Empty;
    public double WidthSharePct { get; set; }
    public double Height { get; set; }
    public int RowCount { get; set; }
}

public sealed class MekkoPlan
{
    public List<MekkoCategoryAllocation> Categories { get; } = new();
    public List<double[]> MatrixRows { get; } = new();
}

public static class MekkoCalculator
{
    private const int TotalRows = 100;

    public static ChartCalculationResult<MekkoPlan> Calculate(IReadOnlyList<MekkoItemInput> items)
    {
        if (items == null || items.Count == 0)
        {
            return ChartCalculationResult<MekkoPlan>.Fail(ErrorCodes.InsufficientSampleOrStat, "不等宽柱形图缺少有效数据。");
        }

        var active = new List<MekkoItemInput>();
        var warnings = new List<ChartWarning>();
        double totalWidth = 0.0;

        foreach (var item in items)
        {
            if (double.IsNaN(item.Width) || double.IsInfinity(item.Width) ||
                double.IsNaN(item.Height) || double.IsInfinity(item.Height) ||
                item.Width < 0 || item.Height < 0)
            {
                return ChartCalculationResult<MekkoPlan>.Fail(ErrorCodes.InvalidNumericOrDomainValue, $"分类「{item.Name}」宽度与高度必须为非负有限数值。");
            }

            if (item.Width == 0.0)
            {
                warnings.Add(new ChartWarning
                {
                    Code = ErrorCodes.BoundaryDegradationWarning,
                    Message = $"分类「{item.Name}」宽度份额为 0，已跳过。"
                });
                continue;
            }

            active.Add(item);
            totalWidth += item.Width;
        }

        if (totalWidth <= 0.0 || active.Count == 0)
        {
            return ChartCalculationResult<MekkoPlan>.Fail(ErrorCodes.InsufficientSampleOrStat, "不等宽柱形图宽度总和必须大于 0。");
        }

        // Largest Remainder method guarantees exact sum == 100 rows
        var exact = active.Select(a => (a.Width / totalWidth) * TotalRows).ToArray();
        var floors = exact.Select(v => (int)Math.Floor(v)).ToArray();
        var remainders = exact.Select((v, idx) => (Index: idx, Rem: v - floors[idx])).ToList();
        var missing = TotalRows - floors.Sum();

        foreach (var entry in remainders.OrderByDescending(r => r.Rem).ThenBy(r => r.Index).Take(missing))
        {
            floors[entry.Index]++;
        }

        var plan = new MekkoPlan();
        var roles = new List<SeriesRoleEntry>();

        for (var c = 0; c < active.Count; c++)
        {
            plan.Categories.Add(new MekkoCategoryAllocation
            {
                Name = active[c].Name,
                WidthSharePct = exact[c],
                Height = active[c].Height,
                RowCount = floors[c]
            });
            roles.Add(new SeriesRoleEntry { Index = c + 1, Role = "primary" });
        }

        for (var c = 0; c < active.Count; c++)
        {
            for (var r = 0; r < floors[c]; r++)
            {
                var row = new double[active.Count];
                row[c] = active[c].Height;
                plan.MatrixRows.Add(row);
            }
        }

        return ChartCalculationResult<MekkoPlan>.Ok(plan, roles, warnings);
    }
}
