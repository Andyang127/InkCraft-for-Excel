using System;
using System.Collections.Generic;
using System.Linq;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class PanelSeriesInput
{
    public string Name { get; set; } = string.Empty;
    public IReadOnlyList<double> Values { get; set; } = Array.Empty<double>();
}

public sealed class PanelSubplotRect
{
    public int Index { get; set; }
    public string Name { get; set; } = string.Empty;
    public int GridRow { get; set; }
    public int GridCol { get; set; }
    public double LeftPt { get; set; }
    public double TopPt { get; set; }
    public double WidthPt { get; set; }
    public double HeightPt { get; set; }
}

public sealed class PanelLayoutPlan
{
    public string GroupId { get; set; } = string.Empty;
    public int GridCols { get; set; }
    public int GridRows { get; set; }
    public double XMin { get; set; }
    public double XMax { get; set; }
    public double YMin { get; set; }
    public double YMax { get; set; }
    public List<PanelSubplotRect> Subplots { get; } = new();
}

public static class PanelLayoutCalculator
{
    public static ChartCalculationResult<PanelLayoutPlan> Calculate(
        IReadOnlyList<double> xValues,
        IReadOnlyList<PanelSeriesInput> series,
        int? overrideCols = null,
        double subplotWidthPt = 240.0,
        double subplotHeightPt = 160.0,
        double gapPt = 12.0)
    {
        if (xValues == null || xValues.Count < 2 || series == null || series.Count < 2 || series.Count > 20)
        {
            return ChartCalculationResult<PanelLayoutPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "面板图需要至少 2 个 X 节点以及 2 至 20 列同量纲 Y 序列。");
        }

        foreach (var x in xValues)
        {
            if (double.IsNaN(x) || double.IsInfinity(x))
            {
                return ChartCalculationResult<PanelLayoutPlan>.Fail(ErrorCodes.InvalidNumericOrDomainValue, "面板图 X 列含非法数值。");
            }
        }

        double yMin = double.PositiveInfinity;
        double yMax = double.NegativeInfinity;

        foreach (var s in series)
        {
            if (s.Values == null || s.Values.Count != xValues.Count)
            {
                return ChartCalculationResult<PanelLayoutPlan>.Fail(ErrorCodes.InvalidNumericOrDomainValue, $"序列「{s.Name}」长度与 X 轴不一致。");
            }
            foreach (var v in s.Values)
            {
                if (double.IsNaN(v) || double.IsInfinity(v))
                {
                    return ChartCalculationResult<PanelLayoutPlan>.Fail(ErrorCodes.InvalidNumericOrDomainValue, $"序列「{s.Name}」含非法数值。");
                }
                if (v < yMin) yMin = v;
                if (v > yMax) yMax = v;
            }
        }

        var defaultCols = Math.Min(3, (int)Math.Ceiling(Math.Sqrt(series.Count)));
        var cols = overrideCols.HasValue && overrideCols.Value >= 1 ? Math.Min(series.Count, overrideCols.Value) : defaultCols;
        var rows = (int)Math.Ceiling((double)series.Count / cols);

        var plan = new PanelLayoutPlan
        {
            GroupId = "IC_GRP_" + DateTime.UtcNow.ToString("yyyyMMddHHmmssfff"),
            GridCols = cols,
            GridRows = rows,
            XMin = xValues.Min(),
            XMax = xValues.Max(),
            YMin = yMin,
            YMax = yMax
        };

        for (var i = 0; i < series.Count; i++)
        {
            var r = i / cols;
            var c = i % cols;
            plan.Subplots.Add(new PanelSubplotRect
            {
                Index = i,
                Name = series[i].Name,
                GridRow = r,
                GridCol = c,
                LeftPt = c * (subplotWidthPt + gapPt),
                TopPt = r * (subplotHeightPt + gapPt),
                WidthPt = subplotWidthPt,
                HeightPt = subplotHeightPt
            });
        }

        var roles = new List<SeriesRoleEntry> { new() { Index = 1, Role = "primary" } };
        return ChartCalculationResult<PanelLayoutPlan>.Ok(plan, roles);
    }
}
