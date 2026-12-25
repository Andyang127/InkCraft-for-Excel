using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public enum StepMode
{
    StepAfter = 0,
    StepBefore = 1
}

public sealed class StepPointInput
{
    public double X { get; set; }
    public double Y { get; set; }
}

public sealed class StepOptions
{
    public StepMode Mode { get; set; } = StepMode.StepAfter;
}

public sealed class StepPlan
{
    public StepMode Mode { get; set; } = StepMode.StepAfter;
    public double MinX { get; set; }
    public double MaxX { get; set; }
    public double MinY { get; set; }
    public double MaxY { get; set; }
    public List<StepPointInput> ExpandedPoints { get; } = new();
}

public static class StepCalculator
{
    public static ChartCalculationResult<StepPlan> Calculate(
        IReadOnlyList<StepPointInput>? points,
        StepOptions? options = null)
    {
        if (points == null || points.Count < 2)
        {
            return ChartCalculationResult<StepPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "阶梯图至少需要 2 个有效坐标点（有序 X + 阶梯数值 Y）。");
        }

        var mode = options?.Mode ?? StepMode.StepAfter;
        var minX = double.PositiveInfinity;
        var maxX = double.NegativeInfinity;
        var minY = double.PositiveInfinity;
        var maxY = double.NegativeInfinity;

        for (var i = 0; i < points.Count; i++)
        {
            var x = points[i].X;
            var y = points[i].Y;
            if (double.IsNaN(x) || double.IsInfinity(x) || double.IsNaN(y) || double.IsInfinity(y))
            {
                return ChartCalculationResult<StepPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"阶梯图第 {i + 1} 个坐标点包含非法数值。");
            }
            if (x < minX) minX = x;
            if (x > maxX) maxX = x;
            if (y < minY) minY = y;
            if (y > maxY) maxY = y;
        }

        var plan = new StepPlan
        {
            Mode = mode,
            MinX = minX,
            MaxX = maxX,
            MinY = minY,
            MaxY = maxY
        };

        plan.ExpandedPoints.Add(new StepPointInput { X = points[0].X, Y = points[0].Y });
        for (var i = 1; i < points.Count; i++)
        {
            var prev = points[i - 1];
            var curr = points[i];
            if (mode == StepMode.StepBefore)
            {
                plan.ExpandedPoints.Add(new StepPointInput { X = prev.X, Y = curr.Y });
            }
            else
            {
                plan.ExpandedPoints.Add(new StepPointInput { X = curr.X, Y = prev.Y });
            }
            plan.ExpandedPoints.Add(new StepPointInput { X = curr.X, Y = curr.Y });
        }

        var roles = new[]
        {
            new SeriesRoleEntry { Index = 1, Role = "primary" }
        };

        return ChartCalculationResult<StepPlan>.Ok(plan, roles);
    }
}
