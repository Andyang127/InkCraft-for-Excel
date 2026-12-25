using System;
using System.Collections.Generic;
using System.Linq;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public enum QuadrantCrosshairMode
{
    Mean,
    Median,
    Custom
}

public sealed class QuadrantOptions
{
    public QuadrantCrosshairMode CrosshairMode { get; set; } = QuadrantCrosshairMode.Mean;
    public double? CustomXCross { get; set; }
    public double? CustomYCross { get; set; }
}

public sealed class QuadrantPointInput
{
    public string Label { get; set; } = string.Empty;
    public double X { get; set; }
    public double Y { get; set; }
}

public sealed class QuadrantPointRow
{
    public string Label { get; set; } = string.Empty;
    public double X { get; set; }
    public double Y { get; set; }
    public int Quadrant { get; set; } // 1: top-right, 2: top-left, 3: bottom-left, 4: bottom-right
}

public sealed class QuadrantPlan
{
    public double XCross { get; set; }
    public double YCross { get; set; }
    public double XMin { get; set; }
    public double XMax { get; set; }
    public double YMin { get; set; }
    public double YMax { get; set; }
    public List<QuadrantPointRow> Points { get; } = new();
}

public static class QuadrantCalculator
{
    public static ChartCalculationResult<QuadrantPlan> Calculate(
        IReadOnlyList<QuadrantPointInput>? items,
        QuadrantOptions? options = null)
    {
        options ??= new QuadrantOptions();
        if (items == null || items.Count < 2)
        {
            return ChartCalculationResult<QuadrantPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "四象限图至少需要 2 个有效散点数据。");
        }

        var xs = new List<double>(items.Count);
        var ys = new List<double>(items.Count);
        for (var i = 0; i < items.Count; i++)
        {
            var x = items[i].X;
            var y = items[i].Y;
            if (double.IsNaN(x) || double.IsInfinity(x) || double.IsNaN(y) || double.IsInfinity(y))
            {
                return ChartCalculationResult<QuadrantPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"四象限图第 {i + 1} 项含非法坐标值。");
            }
            xs.Add(x);
            ys.Add(y);
        }

        double xCross;
        double yCross;
        if (options.CrosshairMode == QuadrantCrosshairMode.Custom &&
            options.CustomXCross.HasValue && options.CustomYCross.HasValue)
        {
            var cx = options.CustomXCross.Value;
            var cy = options.CustomYCross.Value;
            if (double.IsNaN(cx) || double.IsInfinity(cx) || double.IsNaN(cy) || double.IsInfinity(cy))
            {
                return ChartCalculationResult<QuadrantPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    "四象限图自定义十字准线坐标包含非法数值（NaN/Infinity）。");
            }
            xCross = cx;
            yCross = cy;
        }
        else if (options.CrosshairMode == QuadrantCrosshairMode.Median)
        {
            xCross = ComputeMedian(xs);
            yCross = ComputeMedian(ys);
        }
        else
        {
            xCross = xs.Average();
            yCross = ys.Average();
        }

        var xMin = xs.Min();
        var xMax = xs.Max();
        var yMin = ys.Min();
        var yMax = ys.Max();
        var xPad = xMax > xMin ? (xMax - xMin) * 0.1 : 1.0;
        var yPad = yMax > yMin ? (yMax - yMin) * 0.1 : 1.0;

        var plan = new QuadrantPlan
        {
            XCross = xCross,
            YCross = yCross,
            XMin = Math.Min(xMin, xCross) - xPad,
            XMax = Math.Max(xMax, xCross) + xPad,
            YMin = Math.Min(yMin, yCross) - yPad,
            YMax = Math.Max(yMax, yCross) + yPad
        };

        for (var i = 0; i < items.Count; i++)
        {
            var x = items[i].X;
            var y = items[i].Y;
            var q = (x >= xCross, y >= yCross) switch
            {
                (true, true) => 1,
                (false, true) => 2,
                (false, false) => 3,
                (true, false) => 4
            };
            plan.Points.Add(new QuadrantPointRow
            {
                Label = string.IsNullOrWhiteSpace(items[i].Label) ? $"点{i + 1}" : items[i].Label.Trim(),
                X = x,
                Y = y,
                Quadrant = q
            });
        }

        var roles = new[]
        {
            new SeriesRoleEntry { Index = 1, Role = "primary" },
            new SeriesRoleEntry { Index = 2, Role = "referenceLine" },
            new SeriesRoleEntry { Index = 3, Role = "referenceLine" }
        };

        return ChartCalculationResult<QuadrantPlan>.Ok(plan, roles);
    }

    private static double ComputeMedian(List<double> values)
    {
        var sorted = values.OrderBy(v => v).ToList();
        var n = sorted.Count;
        return n % 2 == 1 ? sorted[n / 2] : (sorted[n / 2 - 1] + sorted[n / 2]) / 2.0;
    }
}
