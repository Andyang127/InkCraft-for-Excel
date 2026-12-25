using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public enum HistogramBinMode
{
    AutoScott,
    BinWidth,
    BinCount
}

public sealed class HistogramOptions
{
    public HistogramBinMode Mode { get; set; } = HistogramBinMode.AutoScott;
    public double? BinWidth { get; set; }
    public int? BinCount { get; set; }
    public string SourceRangeRef { get; set; } = "$A$2:$A$100";
}

public sealed class HistogramBin
{
    public double Lower { get; set; }
    public double Upper { get; set; }
    public bool LowerInclusive { get; set; }
    public int Count { get; set; }
    public string Label { get; set; } = string.Empty;
    public string CountIfsFormula { get; set; } = string.Empty;
}

public sealed class HistogramPlan
{
    public double Min { get; set; }
    public double Max { get; set; }
    public double Mean { get; set; }
    public double SampleStdDev { get; set; }
    public double BinWidth { get; set; }
    public List<HistogramBin> Bins { get; } = new();
}

public static class HistogramCalculator
{
    public static ChartCalculationResult<HistogramPlan> Calculate(
        IReadOnlyList<double> values,
        HistogramOptions? options = null)
    {
        options ??= new HistogramOptions();
        if (values == null || values.Count < 2)
        {
            return ChartCalculationResult<HistogramPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "直方图至少需要 2 个有效数值样本（n >= 2）。");
        }

        for (var i = 0; i < values.Count; i++)
        {
            if (double.IsNaN(values[i]) || double.IsInfinity(values[i]))
            {
                return ChartCalculationResult<HistogramPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    "直方图数据包含非有限数值（NaN/Infinity）。");
            }
        }

        var n = values.Count;
        var min = values.Min();
        var max = values.Max();
        var mean = values.Average();
        var sumSq = values.Sum(v => (v - mean) * (v - mean));
        var stdDev = Math.Sqrt(sumSq / (n - 1));
        var range = max - min;

        var warnings = new List<ChartWarning>();
        var roles = new List<SeriesRoleEntry> { new() { Index = 1, Role = "primary" } };
        var plan = new HistogramPlan
        {
            Min = min,
            Max = max,
            Mean = mean,
            SampleStdDev = stdDev
        };

        var srcRef = string.IsNullOrWhiteSpace(options.SourceRangeRef) ? "$A$2:$A$100" : options.SourceRangeRef;

        if (range == 0.0 || stdDev == 0.0)
        {
            warnings.Add(new ChartWarning
            {
                Code = ErrorCodes.BoundaryDegradationWarning,
                Message = "数据无变异（极差为 0），已自动合并为单箱。"
            });
            plan.BinWidth = 0.0;
            var fVal = FormatNumber(min);
            plan.Bins.Add(new HistogramBin
            {
                Lower = min,
                Upper = max,
                LowerInclusive = true,
                Count = n,
                Label = $"[{FormatLabel(min)}, {FormatLabel(max)}]",
                CountIfsFormula = $"=COUNTIFS({srcRef},\">={fVal}\",{srcRef},\"<={fVal}\")"
            });
            return ChartCalculationResult<HistogramPlan>.Ok(plan, roles, warnings);
        }

        double binWidth;
        int binCount;

        switch (options.Mode)
        {
            case HistogramBinMode.BinWidth:
                if (!options.BinWidth.HasValue || options.BinWidth.Value <= 0 || double.IsNaN(options.BinWidth.Value) || double.IsInfinity(options.BinWidth.Value))
                {
                    return ChartCalculationResult<HistogramPlan>.Fail(
                        ErrorCodes.InvalidNumericOrDomainValue,
                        "手动箱宽必须为大于 0 的有限数值。");
                }
                binWidth = options.BinWidth.Value;
                binCount = Math.Max(1, (int)Math.Ceiling(range / binWidth));
                break;

            case HistogramBinMode.BinCount:
                if (!options.BinCount.HasValue || options.BinCount.Value < 1)
                {
                    return ChartCalculationResult<HistogramPlan>.Fail(
                        ErrorCodes.InvalidNumericOrDomainValue,
                        "手动箱数必须为 >= 1 的整数。");
                }
                binCount = options.BinCount.Value;
                binWidth = range / binCount;
                break;

            default: // AutoScott
                if (n < 5)
                {
                    binCount = Math.Min(5, n);
                    binWidth = range / binCount;
                    warnings.Add(new ChartWarning
                    {
                        Code = ErrorCodes.BoundaryDegradationWarning,
                        Message = $"样本量偏少（n={n} < 5），已回退为 {binCount} 个等宽箱。"
                    });
                }
                else
                {
                    binWidth = 3.49 * stdDev / Math.Pow(n, 1.0 / 3.0);
                    binCount = Math.Max(1, (int)Math.Ceiling(range / binWidth));
                }
                break;
        }

        plan.BinWidth = binWidth;
        var eps = 1e-12 * Math.Max(1.0, Math.Abs(max));

        for (var i = 0; i < binCount; i++)
        {
            var lower = min + i * binWidth;
            var upper = (i == binCount - 1 && options.Mode == HistogramBinMode.BinCount)
                ? max
                : min + (i + 1) * binWidth;
            var effectiveUpper = i == binCount - 1 ? Math.Max(upper, max) + eps : upper;
            var isFirst = i == 0;

            var count = 0;
            for (var j = 0; j < n; j++)
            {
                var v = values[j];
                var passLower = isFirst ? v >= lower - eps : v > lower;
                var passUpper = v <= effectiveUpper;
                if (passLower && passUpper) count++;
            }

            var fLower = FormatNumber(lower);
            var fUpper = FormatNumber(i == binCount - 1 ? Math.Max(upper, max) + eps : upper);
            var lowerOp = isFirst ? ">=" : ">";

            plan.Bins.Add(new HistogramBin
            {
                Lower = lower,
                Upper = upper,
                LowerInclusive = isFirst,
                Count = count,
                Label = $"{(isFirst ? "[" : "(")}{FormatLabel(lower)}, {FormatLabel(upper)}]",
                CountIfsFormula = $"=COUNTIFS({srcRef},\"{lowerOp}{fLower}\",{srcRef},\"<={fUpper}\")"
            });
        }

        return ChartCalculationResult<HistogramPlan>.Ok(plan, roles, warnings);
    }

    private static string FormatNumber(double value) => value.ToString("G17", CultureInfo.InvariantCulture);

    private static string FormatLabel(double value) => Math.Round(value, 2).ToString("G", CultureInfo.InvariantCulture);
}
