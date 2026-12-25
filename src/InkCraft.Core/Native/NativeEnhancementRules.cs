using System;
using System.Collections.Generic;
using InkCraft.Core.Host;

namespace InkCraft.Core.Native;

public enum YAxisZeroAction
{
    Reject = 0,
    SetMinimumZero = 1,
    SetMaximumZero = 2,
    SkipMixedSign = 3,
    SkipAllZero = 4
}

public enum TrendlineKind
{
    Linear = -4132,
    Logarithmic = -4133,
    Polynomial = 3,
    Power = 4,
    Exponential = 5,
    MovingAvg = 6
}

public enum ErrorBarKind
{
    StandardDeviation = -4155,
    StandardError = 4,
    Percentage = 2,
    FixedValue = 1
}

public sealed class YAxisZeroEvaluation
{
    public bool Allowed { get; set; }
    public YAxisZeroAction Action { get; set; }
    public string? ErrorCode { get; set; }
    public string Message { get; set; } = string.Empty;
}

public sealed class BarReverseEvaluation
{
    public bool Allowed { get; set; }
    public bool ReversePlotOrder { get; set; }
    public bool SetCategoryTickLabelLow { get; set; }
    public string? ErrorCode { get; set; }
    public string Message { get; set; } = string.Empty;
}

public sealed class NativeGuardEvaluation
{
    public bool Allowed { get; set; }
    public string? ErrorCode { get; set; }
    public string Message { get; set; } = string.Empty;
}

public static class NativeEnhancementRules
{
    private static readonly HashSet<int> ChartTypes3D = new()
    {
        -4100, -4101, -4102, -4098,
        54, 55, 56, 60, 61, 62, 70, 78, 79,
        83, 84, 85, 86, 87,
        92, 93, 94, 95, 96, 97, 98,
        99, 100, 101, 102, 103, 104, 105,
        106, 107, 108, 109, 110, 111, 112
    };

    private static readonly HashSet<int> Stacked100Types = new()
    {
        53, 59, 64, 67, 77
    };

    private static readonly HashSet<int> All2DStackedTypes = new()
    {
        52, 53, 58, 59, 63, 64, 66, 67, 76, 77
    };

    private static readonly HashSet<int> NoValueAxisTypes = new()
    {
        5, -4120, 68, 69, 71, 80, 117, 120, 123, 140
    };

    private static readonly HashSet<int> RadarOrNonTrendTypes = new()
    {
        -4151, 81, 82, 5, -4120, 68, 69, 71, 80, 117, 118, 119, 120, 121, 122, 123, 140
    };

    private static readonly HashSet<int> Bar2DTypes = new()
    {
        57, 58, 59
    };

    public static bool Is3DChart(int chartType) => ChartTypes3D.Contains(chartType);
    public static bool Is100PercentStacked(int chartType) => Stacked100Types.Contains(chartType);
    public static bool Is2DStacked(int chartType) => All2DStackedTypes.Contains(chartType);
    public static bool Is2DBar(int chartType) => Bar2DTypes.Contains(chartType);

    public static YAxisZeroEvaluation EvaluateYAxisZeroing(
        int chartType,
        bool isLogScale,
        IReadOnlyList<double>? values)
    {
        if (Is3DChart(chartType))
        {
            return new YAxisZeroEvaluation
            {
                Allowed = false,
                Action = YAxisZeroAction.Reject,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "3D 图表不支持强制 Y 轴归零（IC-E006）。"
            };
        }

        if (NoValueAxisTypes.Contains(chartType))
        {
            return new YAxisZeroEvaluation
            {
                Allowed = false,
                Action = YAxisZeroAction.Reject,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "当前图表类型不含直角数值 Y 轴，不支持归零（IC-E006）。"
            };
        }

        if (Is100PercentStacked(chartType))
        {
            return new YAxisZeroEvaluation
            {
                Allowed = false,
                Action = YAxisZeroAction.Reject,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "百分比堆积图表纵轴固定为 0%–100%，无需且不支持强制归零（IC-E006）。"
            };
        }

        if (isLogScale)
        {
            return new YAxisZeroEvaluation
            {
                Allowed = false,
                Action = YAxisZeroAction.Reject,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "对数坐标轴定义域要求严格大于 0，不能强制从 0 开始（IC-E006）。"
            };
        }

        var hasAny = false;
        var min = double.PositiveInfinity;
        var max = double.NegativeInfinity;
        if (values != null)
        {
            foreach (var v in values)
            {
                if (double.IsNaN(v) || double.IsInfinity(v)) continue;
                hasAny = true;
                if (v < min) min = v;
                if (v > max) max = v;
            }
        }

        if (!hasAny || (min == 0.0 && max == 0.0))
        {
            return new YAxisZeroEvaluation
            {
                Allowed = true,
                Action = YAxisZeroAction.SkipAllZero,
                Message = "当前图表数值全为 0 或无有效数值，已跳过归零。"
            };
        }

        if (min >= 0.0 && max > 0.0)
        {
            return new YAxisZeroEvaluation
            {
                Allowed = true,
                Action = YAxisZeroAction.SetMinimumZero,
                Message = "已将纵轴下限强制归零（MinimumScale = 0）。"
            };
        }

        if (max <= 0.0 && min < 0.0)
        {
            return new YAxisZeroEvaluation
            {
                Allowed = true,
                Action = YAxisZeroAction.SetMaximumZero,
                Message = "检测到全负值序列，可将纵轴上限归零（MaximumScale = 0）。"
            };
        }

        return new YAxisZeroEvaluation
        {
            Allowed = true,
            Action = YAxisZeroAction.SkipMixedSign,
            Message = "数据同时包含正负值，0 刻度线已在区间内，已跳过强制归零。"
        };
    }

    public static BarReverseEvaluation EvaluateBarReverse(int chartType, IReadOnlyList<double>? values)
    {
        if (!Is2DBar(chartType))
        {
            return new BarReverseEvaluation
            {
                Allowed = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "「条形图倒序」仅支持 2D 水平条形图（簇状/堆积/百分比堆积条形图）（IC-E006）。"
            };
        }

        var hasNegative = false;
        if (values != null)
        {
            foreach (var v in values)
            {
                if (!double.IsNaN(v) && !double.IsInfinity(v) && v < 0.0)
                {
                    hasNegative = true;
                    break;
                }
            }
        }

        return new BarReverseEvaluation
        {
            Allowed = true,
            ReversePlotOrder = true,
            SetCategoryTickLabelLow = hasNegative,
            Message = hasNegative
                ? "已将 2D 条形图分类轴倒序，并将分类标签移至低位（Low）以防负值遮挡。"
                : "已将 2D 条形图分类轴倒序（第一名置顶）。"
        };
    }

    public static NativeGuardEvaluation EvaluateTrendline(
        int chartType,
        TrendlineKind kind,
        IReadOnlyList<double>? xValues,
        IReadOnlyList<double>? yValues,
        int polynomialOrder = 2)
    {
        if (Is3DChart(chartType) || Is2DStacked(chartType) || RadarOrNonTrendTypes.Contains(chartType))
        {
            return new NativeGuardEvaluation
            {
                Allowed = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "3D 图表、堆积图表及非直角图表不支持添加趋势线（IC-E006）。"
            };
        }

        var finiteY = new List<double>();
        if (yValues != null)
        {
            foreach (var y in yValues)
            {
                if (!double.IsNaN(y) && !double.IsInfinity(y)) finiteY.Add(y);
            }
        }

        var minPoints = kind == TrendlineKind.Polynomial ? Math.Max(3, polynomialOrder + 1) : 2;
        if (finiteY.Count < minPoints)
        {
            return new NativeGuardEvaluation
            {
                Allowed = false,
                ErrorCode = ErrorCodes.InsufficientSampleOrStat,
                Message = $"趋势线拟合至少需要 {minPoints} 个有效数值点（IC-E011）。"
            };
        }

        var finiteX = new List<double>();
        if (xValues != null)
        {
            foreach (var x in xValues)
            {
                if (!double.IsNaN(x) && !double.IsInfinity(x)) finiteX.Add(x);
            }
        }
        if (finiteX.Count == 0)
        {
            for (var i = 1; i <= finiteY.Count; i++) finiteX.Add(i);
        }

        if (kind == TrendlineKind.Logarithmic || kind == TrendlineKind.Power)
        {
            foreach (var x in finiteX)
            {
                if (x <= 0.0)
                {
                    return new NativeGuardEvaluation
                    {
                        Allowed = false,
                        ErrorCode = ErrorCodes.InsufficientSampleOrStat,
                        Message = "对数/幂函数趋势线要求所有 X 值严格大于 0（IC-E011）。"
                    };
                }
            }
        }

        if (kind == TrendlineKind.Exponential || kind == TrendlineKind.Power)
        {
            foreach (var y in finiteY)
            {
                if (y <= 0.0)
                {
                    return new NativeGuardEvaluation
                    {
                        Allowed = false,
                        ErrorCode = ErrorCodes.InsufficientSampleOrStat,
                        Message = "指数/幂函数趋势线要求所有 Y 值严格大于 0（IC-E011）。"
                    };
                }
            }
        }

        return new NativeGuardEvaluation { Allowed = true, Message = "趋势线校验通过。" };
    }

    public static NativeGuardEvaluation EvaluateErrorBar(int chartType)
    {
        if (Is3DChart(chartType) || RadarOrNonTrendTypes.Contains(chartType))
        {
            return new NativeGuardEvaluation
            {
                Allowed = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "3D 图表及饼图/雷达图等类型不支持添加误差线（IC-E006）。"
            };
        }

        return new NativeGuardEvaluation { Allowed = true, Message = "误差线校验通过（支持 2D 簇状、折线、散点及 2D 堆积图）。" };
    }
}
