using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public enum SpcMode
{
    Imr,
    ThreeSigma
}

public sealed class SpcOptions
{
    public SpcMode Mode { get; set; } = SpcMode.Imr;
    public bool ClampLclToZero { get; set; }
    public bool IncludeMrChart { get; set; }
}

public sealed class SpcPointInput
{
    public string Label { get; set; } = string.Empty;
    public double? Value { get; set; }
}

public sealed class SpcComputedPoint
{
    public string Label { get; set; } = string.Empty;
    public double Value { get; set; }
    public double? MovingRange { get; set; }
    public bool IsOutlier { get; set; }
    public bool IsMrOutlier { get; set; }
}

public sealed class SpcPlan
{
    public SpcMode Mode { get; set; }
    public bool IncludeMrChart { get; set; }
    public double Cl { get; set; }
    public double Ucl { get; set; }
    public double Lcl { get; set; }
    public double MrBar { get; set; }
    public double UclMr { get; set; }
    public double LclMr { get; set; }
    public double SampleStdDev { get; set; }
    public List<SpcComputedPoint> Points { get; } = new();
    public List<int> OutlierIndices { get; } = new();
    public List<int> MrOutlierIndices { get; } = new();
}

public static class SpcCalculator
{
    public const double ConstantE2 = 2.660;
    public const double ConstantD3 = 0.0;
    public const double ConstantD4 = 3.267;
    public const double ConstantD2 = 1.128;

    public static ChartCalculationResult<SpcPlan> Calculate(
        IReadOnlyList<SpcPointInput>? rawPoints,
        SpcOptions? options = null)
    {
        options ??= new SpcOptions();
        if (rawPoints == null || rawPoints.Count == 0)
        {
            return ChartCalculationResult<SpcPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "控制图至少需要 2 个有效实测样本。");
        }

        var valid = new List<(string Label, double Value)>();
        for (var i = 0; i < rawPoints.Count; i++)
        {
            var pt = rawPoints[i];
            if (!pt.Value.HasValue) continue;
            var v = pt.Value.Value;
            if (double.IsNaN(v) || double.IsInfinity(v))
            {
                return ChartCalculationResult<SpcPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"控制图第 {i + 1} 个样本含非法数值。");
            }
            var lbl = string.IsNullOrWhiteSpace(pt.Label) ? (valid.Count + 1).ToString() : pt.Label.Trim();
            valid.Add((lbl, v));
        }

        if (valid.Count < 2)
        {
            return ChartCalculationResult<SpcPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                $"控制图有效样本量不足（仅 {valid.Count} 个，至少需要 2 个）。");
        }

        var allEqual = true;
        double firstVal = valid[0].Value;
        double sum = 0.0;
        for (var i = 0; i < valid.Count; i++)
        {
            sum += valid[i].Value;
            if (valid[i].Value != firstVal) allEqual = false;
        }
        var cl = allEqual ? firstVal : sum / valid.Count;

        double mrSum = 0.0;
        var mrs = new double?[valid.Count];
        for (var i = 1; i < valid.Count; i++)
        {
            var mr = Math.Abs(valid[i].Value - valid[i - 1].Value);
            mrs[i] = mr;
            mrSum += mr;
        }
        var mrBar = allEqual ? 0.0 : mrSum / (valid.Count - 1);

        double sqSum = 0.0;
        for (var i = 0; i < valid.Count; i++)
        {
            var d = valid[i].Value - cl;
            sqSum += d * d;
        }
        var stdDev = allEqual ? 0.0 : Math.Sqrt(sqSum / (valid.Count - 1));

        double ucl;
        double lcl;
        bool zeroVariance = false;
        var warnings = new List<ChartWarning>();
        if (options.Mode == SpcMode.Imr)
        {
            zeroVariance = allEqual || mrBar == 0.0;
            ucl = zeroVariance ? cl : cl + ConstantE2 * mrBar;
            lcl = zeroVariance ? cl : cl - ConstantE2 * mrBar;
            if (zeroVariance)
            {
                warnings.Add(new ChartWarning
                {
                    Code = ErrorCodes.BoundaryDegradationWarning,
                    Message = "数据无变异（MR̄ = 0），控制限已退化为与中心线重合。"
                });
            }
        }
        else
        {
            zeroVariance = allEqual || stdDev == 0.0;
            ucl = zeroVariance ? cl : cl + 3.0 * stdDev;
            lcl = zeroVariance ? cl : cl - 3.0 * stdDev;
            if (zeroVariance)
            {
                warnings.Add(new ChartWarning
                {
                    Code = ErrorCodes.BoundaryDegradationWarning,
                    Message = "数据无变异（样本标准差 s = 0），控制限已退化为与中心线重合。"
                });
            }
        }

        if (options.ClampLclToZero && lcl < 0.0) lcl = 0.0;

        var uclMr = ConstantD4 * mrBar;
        var lclMr = ConstantD3 * mrBar;

        var plan = new SpcPlan
        {
            Mode = options.Mode,
            IncludeMrChart = options.IncludeMrChart && options.Mode == SpcMode.Imr,
            Cl = cl,
            Ucl = ucl,
            Lcl = lcl,
            MrBar = mrBar,
            UclMr = uclMr,
            LclMr = lclMr,
            SampleStdDev = stdDev
        };

        for (var i = 0; i < valid.Count; i++)
        {
            var val = valid[i].Value;
            var isOut = !zeroVariance && (val > ucl || val < lcl);
            var isMrOut = !zeroVariance && mrs[i].HasValue && mrs[i]!.Value > uclMr;
            if (isOut) plan.OutlierIndices.Add(i);
            if (isMrOut) plan.MrOutlierIndices.Add(i);
            plan.Points.Add(new SpcComputedPoint
            {
                Label = valid[i].Label,
                Value = val,
                MovingRange = mrs[i],
                IsOutlier = isOut,
                IsMrOutlier = isMrOut
            });
        }

        var roles = new[]
        {
            new SeriesRoleEntry { Index = 1, Role = "primary" },
            new SeriesRoleEntry { Index = 2, Role = "referenceLine" },
            new SeriesRoleEntry { Index = 3, Role = "referenceLine" },
            new SeriesRoleEntry { Index = 4, Role = "referenceLine" },
            new SeriesRoleEntry { Index = 5, Role = "outlier" }
        };

        return ChartCalculationResult<SpcPlan>.Ok(plan, roles, warnings);
    }
}
