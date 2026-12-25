using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class GaugeInput
{
    public double Current { get; set; }
    public double Min { get; set; }
    public double Max { get; set; }
    public IReadOnlyList<double> Thresholds { get; set; } = Array.Empty<double>();
    public double PointerWidth { get; set; } = 2.0;
}

public sealed class GaugePlan
{
    public double DisplayValue { get; set; }
    public double ClampedPct { get; set; }
    public double FirstSliceAngle { get; set; } = 270.0;
    public List<double> DonutSlices { get; } = new();
    public List<double> PointerSlices { get; } = new();
    public int BandCount { get; set; }
}

public static class GaugeCalculator
{
    public static ChartCalculationResult<GaugePlan> Calculate(GaugeInput input)
    {
        if (input == null || !IsFinite(input.Current) || !IsFinite(input.Min) || !IsFinite(input.Max) ||
            !IsFinite(input.PointerWidth) || input.PointerWidth <= 0 || input.PointerWidth >= 50)
        {
            return ChartCalculationResult<GaugePlan>.Fail(ErrorCodes.InvalidNumericOrDomainValue, "仪表盘参数含非法值。");
        }

        if (input.Max <= input.Min)
        {
            return ChartCalculationResult<GaugePlan>.Fail(ErrorCodes.InvalidNumericOrDomainValue, "仪表盘最大值必须严格大于最小值（max > min）。");
        }

        var thresholds = input.Thresholds ?? Array.Empty<double>();
        if (thresholds.Count != 0 && thresholds.Count != 2 && thresholds.Count != 4)
        {
            return ChartCalculationResult<GaugePlan>.Fail(ErrorCodes.InvalidNumericOrDomainValue, "仪表盘分段切点须为 0 个（无分段）、2 个（3 段）或 4 个（5 段）。");
        }

        var prev = input.Min;
        foreach (var t in thresholds)
        {
            if (!IsFinite(t) || t <= prev || t >= input.Max)
            {
                return ChartCalculationResult<GaugePlan>.Fail(ErrorCodes.InvalidNumericOrDomainValue, "仪表盘分段阈值必须严格递增且位于 (min, max) 区间内。");
            }
            prev = t;
        }

        var span = input.Max - input.Min;
        var rawPct = (input.Current - input.Min) / span;
        var warnings = new List<ChartWarning>();
        var clampedPct = rawPct;
        if (rawPct < 0.0 || rawPct > 1.0)
        {
            clampedPct = Math.Max(0.0, Math.Min(1.0, rawPct));
            warnings.Add(new ChartWarning
            {
                Code = ErrorCodes.BoundaryDegradationWarning,
                Message = $"当前值 {input.Current} 超出 [{input.Min}, {input.Max}]，指针已钳位至边界。"
            });
        }

        var w = input.PointerWidth;
        var pos = Math.Max(0.0, Math.Min(100.0 - w, clampedPct * 100.0 - w / 2.0));
        var plan = new GaugePlan
        {
            DisplayValue = input.Current,
            ClampedPct = clampedPct,
            FirstSliceAngle = 270.0,
            BandCount = thresholds.Count == 0 ? 1 : thresholds.Count + 1
        };

        if (thresholds.Count == 0)
        {
            plan.DonutSlices.Add(100.0);
        }
        else
        {
            var prevEdge = input.Min;
            foreach (var t in thresholds)
            {
                plan.DonutSlices.Add(((t - prevEdge) / span) * 100.0);
                prevEdge = t;
            }
            plan.DonutSlices.Add(((input.Max - prevEdge) / span) * 100.0);
        }
        plan.DonutSlices.Add(100.0); // Bottom invisible semicircle

        plan.PointerSlices.Add(pos);
        plan.PointerSlices.Add(w);
        plan.PointerSlices.Add(200.0 - pos - w);

        var roles = new List<SeriesRoleEntry>
        {
            new() { Index = 1, Role = "thresholdBand" },
            new() { Index = 2, Role = "primary" }
        };

        return ChartCalculationResult<GaugePlan>.Ok(plan, roles, warnings);
    }

    private static bool IsFinite(double v) => !double.IsNaN(v) && !double.IsInfinity(v);
}
