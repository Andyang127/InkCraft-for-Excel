using System;
using System.Collections.Generic;
using System.Globalization;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;
using InkCraft.Core.Native;
using InkCraft.Excel.Engine;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Native;

public sealed class TrendlineOrErrorBarRequest
{
    public string Mode { get; set; } = "trendline"; // "trendline" | "errorBar"
    public TrendlineKind TrendlineKind { get; set; } = TrendlineKind.Linear;
    public int PolynomialOrder { get; set; } = 2;
    public bool DisplayEquation { get; set; } = true;
    public bool DisplayRSquared { get; set; } = true;
    public ErrorBarKind ErrorBarKind { get; set; } = ErrorBarKind.StandardDeviation;
    public double ErrorBarAmount { get; set; } = 1.0;
}

public static class ExcelNativeEnhancementService
{
    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlPrimary = 1;
    private const int XlSecondary = 2;
    private const int XlScaleLogarithmic = -4133;
    private const int XlTickLabelPositionLow = -4134;
    private const int XlErrorBarDirectionY = 1;
    private const int XlErrorBarIncludeBoth = 1;

    private static readonly HashSet<string> AuxiliaryRoles = new(StringComparer.OrdinalIgnoreCase)
    {
        "transparentSpacer", "thresholdBand", "referenceLine", "labelHelper", "outlier"
    };

    public static EngineActionResult ZeroYAxis(
        dynamic wb,
        dynamic sheet,
        dynamic chartObj,
        Func<bool>? confirmAllNegative = null)
    {
        if (chartObj == null)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = "请先选中一个图表。" };
        }

        dynamic ch = chartObj.Chart;
        var chartType = SafeChartType((object)ch);
        var isLog = IsValueAxisLogScale((object)ch);
        var meta = ExtractMetadata((object)chartObj);
        var values = CollectPrimarySeriesValues((object)ch, meta);
        var eval = NativeEnhancementRules.EvaluateYAxisZeroing(chartType, isLog, values);
        if (!eval.Allowed)
        {
            return new EngineActionResult { Success = false, ErrorCode = eval.ErrorCode, Message = eval.Message };
        }

        if (eval.Action == YAxisZeroAction.SkipAllZero || eval.Action == YAxisZeroAction.SkipMixedSign)
        {
            return new EngineActionResult { Success = true, Message = eval.Message };
        }

        if (eval.Action == YAxisZeroAction.SetMaximumZero)
        {
            if (confirmAllNegative != null && !confirmAllNegative())
            {
                return new EngineActionResult { Success = true, Message = "已取消全负值纵轴上限归零操作。" };
            }
            ExcelStyleRollbackManager.CaptureBeforeMutation(wb, sheet, chartObj);
            ch.Axes(XlValue, XlPrimary).MaximumScale = 0.0;
            return new EngineActionResult { Success = true, Message = "已将全负值图表纵轴上限归零（MaximumScale = 0）。" };
        }

        ExcelStyleRollbackManager.CaptureBeforeMutation(wb, sheet, chartObj);
        ch.Axes(XlValue, XlPrimary).MinimumScale = 0.0;
        return new EngineActionResult { Success = true, Message = eval.Message };
    }

    public static EngineActionResult ReverseBarCategories(dynamic wb, dynamic sheet, dynamic chartObj)
    {
        if (chartObj == null)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = "请先选中一个 2D 条形图。" };
        }

        dynamic ch = chartObj.Chart;
        var chartType = SafeChartType((object)ch);
        var values = CollectAllSeriesValues((object)ch);
        var eval = NativeEnhancementRules.EvaluateBarReverse(chartType, values);
        if (!eval.Allowed)
        {
            return new EngineActionResult { Success = false, ErrorCode = eval.ErrorCode, Message = eval.Message };
        }

        ExcelStyleRollbackManager.CaptureBeforeMutation(wb, sheet, chartObj);
        dynamic catAxis = ch.Axes(XlCategory, XlPrimary);
        catAxis.ReversePlotOrder = true;
        // Review Focus #3: NEVER set xlValue.TickLabelPosition = High; set xlCategory = Low (-4134) if negatives exist!
        if (eval.SetCategoryTickLabelLow)
        {
            catAxis.TickLabelPosition = XlTickLabelPositionLow;
        }
        return new EngineActionResult { Success = true, Message = eval.Message };
    }

    public static EngineActionResult ApplyTrendlineOrErrorBar(
        dynamic wb,
        dynamic sheet,
        dynamic chartObj,
        TrendlineOrErrorBarRequest request)
    {
        if (chartObj == null)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = "请先选中一个图表。" };
        }

        dynamic ch = chartObj.Chart;
        var chartType = SafeChartType((object)ch);
        var count = SafeSeriesCount((object)ch);
        if (count <= 0)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.InsufficientSampleOrStat, Message = "当前图表不含数据序列。" };
        }

        var meta = ExtractMetadata((object)chartObj);
        var auxIndices = GetAuxiliarySeriesIndices(meta);
        var targetIdx = FindFirstBusinessSeriesIndex((object)ch, auxIndices);
        if (targetIdx <= 0)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.InsufficientSampleOrStat, Message = "当前图表不含可添加趋势线/误差线的业务数据序列。" };
        }

        if (string.Equals(request.Mode, "errorBar", StringComparison.OrdinalIgnoreCase))
        {
            var ebEval = NativeEnhancementRules.EvaluateErrorBar(chartType);
            if (!ebEval.Allowed)
            {
                return new EngineActionResult { Success = false, ErrorCode = ebEval.ErrorCode, Message = ebEval.Message };
            }

            ExcelStyleRollbackManager.CaptureBeforeMutation(wb, sheet, chartObj);
            dynamic s = ch.SeriesCollection(targetIdx);
            if (request.ErrorBarKind == ErrorBarKind.StandardError)
            {
                s.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludeBoth, (int)request.ErrorBarKind);
            }
            else
            {
                s.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludeBoth, (int)request.ErrorBarKind, request.ErrorBarAmount);
            }
            return new EngineActionResult { Success = true, Message = $"已为主序列添加误差线（{request.ErrorBarKind}）。" };
        }

        dynamic targetSeries = ch.SeriesCollection(targetIdx);
        var xVals = ExtractNumericArray((object)targetSeries, isX: true);
        var yVals = ExtractNumericArray((object)targetSeries, isX: false);
        var trEval = NativeEnhancementRules.EvaluateTrendline(chartType, request.TrendlineKind, xVals, yVals, request.PolynomialOrder);
        if (!trEval.Allowed)
        {
            return new EngineActionResult { Success = false, ErrorCode = trEval.ErrorCode, Message = trEval.Message };
        }

        ExcelStyleRollbackManager.CaptureBeforeMutation(wb, sheet, chartObj);
        dynamic tl = request.TrendlineKind == TrendlineKind.Polynomial
            ? targetSeries.Trendlines().Add(Type: (int)request.TrendlineKind, Order: Math.Max(2, request.PolynomialOrder))
            : targetSeries.Trendlines().Add(Type: (int)request.TrendlineKind);
        try
        {
            tl.DisplayEquation = request.DisplayEquation;
            tl.DisplayRSquared = request.DisplayRSquared;
        }
        catch { /* ignore */ }

        return new EngineActionResult { Success = true, Message = $"已为主序列添加趋势线（{request.TrendlineKind}）。" };
    }

    public static EngineActionResult SyncSecondaryAxisColor(dynamic wb, dynamic sheet, dynamic chartObj)
    {
        if (chartObj == null)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = "请先选中包含双纵轴的图表。" };
        }

        dynamic ch = chartObj.Chart;
        var hasSecondary = HasSecondaryValueAxis((object)ch);
        if (!hasSecondary)
        {
            return new EngineActionResult
            {
                Success = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "当前图表未启用次坐标轴，无法执行双轴配色同步（IC-E006）。"
            };
        }

        var meta = ExtractMetadata((object)chartObj);
        var auxIndices = GetAuxiliarySeriesIndices(meta);
        var primaryColor = FindFirstSeriesColor((object)ch, XlPrimary, auxIndices);
        var secondaryColor = FindFirstSeriesColor((object)ch, XlSecondary, auxIndices);
        if (!primaryColor.HasValue || !secondaryColor.HasValue)
        {
            return new EngineActionResult
            {
                Success = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "未能从主/次坐标轴的有效业务序列中提取配色（IC-E006）。"
            };
        }

        ExcelStyleRollbackManager.CaptureBeforeMutation(wb, sheet, chartObj);
        ApplyAxisColor((object)ch, XlPrimary, primaryColor.Value);
        ApplyAxisColor((object)ch, XlSecondary, secondaryColor.Value);
        return new EngineActionResult { Success = true, Message = "已将主/次纵轴刻度、轴线及标题颜色同步至对应业务序列。" };
    }

    private static int SafeChartType(object chartObj)
    {
        dynamic ch = chartObj;
        try { return Convert.ToInt32(ch.ChartType); } catch { return 0; }
    }

    private static int SafeSeriesCount(object chartObj)
    {
        dynamic ch = chartObj;
        try { return Convert.ToInt32(ch.SeriesCollection().Count); } catch { return 0; }
    }

    private static bool IsValueAxisLogScale(object chartObj)
    {
        dynamic ch = chartObj;
        try
        {
            return Convert.ToInt32(ch.Axes(XlValue, XlPrimary).ScaleType) == XlScaleLogarithmic;
        }
        catch { return false; }
    }

    private static bool HasSecondaryValueAxis(object chartObj)
    {
        dynamic ch = chartObj;
        try
        {
            if (Convert.ToBoolean(ch.HasAxis(XlValue, XlSecondary))) return true;
        }
        catch { /* fallback to checking series AxisGroup */ }

        var count = SafeSeriesCount(chartObj);
        for (var i = 1; i <= count; i++)
        {
            try
            {
                if (Convert.ToInt32(ch.SeriesCollection(i).AxisGroup) == XlSecondary) return true;
            }
            catch { /* ignore */ }
        }
        return false;
    }

    private static List<double> CollectPrimarySeriesValues(object chartObj, InkCraftMetadata? meta)
    {
        dynamic ch = chartObj;
        var list = new List<double>();
        var skipRoles = new HashSet<int>();
        if (meta != null)
        {
            foreach (var r in meta.SeriesRoles)
            {
                if (string.Equals(r.Role, "transparentSpacer", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(r.Role, "labelHelper", StringComparison.OrdinalIgnoreCase))
                {
                    skipRoles.Add(r.Index);
                }
            }
        }
        var count = SafeSeriesCount(chartObj);
        for (var i = 1; i <= count; i++)
        {
            if (skipRoles.Contains(i)) continue;
            try
            {
                dynamic ser = ch.SeriesCollection(i);
                var grp = XlPrimary;
                try { grp = Convert.ToInt32(ser.AxisGroup); } catch { grp = XlPrimary; }
                if (grp != XlPrimary) continue;
                list.AddRange(ExtractNumericArray((object)ser, isX: false));
            }
            catch { /* ignore */ }
        }
        return list;
    }

    private static int FindFirstBusinessSeriesIndex(object chartObj, HashSet<int> auxIndices)
    {
        var count = SafeSeriesCount(chartObj);
        for (var i = 1; i <= count; i++)
        {
            if (!auxIndices.Contains(i)) return i;
        }
        return count > 0 ? 1 : 0;
    }

    private static List<double> CollectAllSeriesValues(object chartObj)
    {
        dynamic ch = chartObj;
        var list = new List<double>();
        var count = SafeSeriesCount(chartObj);
        for (var i = 1; i <= count; i++)
        {
            try
            {
                object ser = ch.SeriesCollection(i);
                list.AddRange(ExtractNumericArray(ser, isX: false));
            }
            catch { /* ignore */ }
        }
        return list;
    }

    private static List<double> ExtractNumericArray(object seriesObj, bool isX)
    {
        dynamic s = seriesObj;
        var list = new List<double>();
        object? raw = null;
        try { raw = isX ? s.XValues : s.Values; } catch { return list; }
        if (raw is Array arr)
        {
            foreach (var item in arr)
            {
                if (TryToDouble(item, out var d)) list.Add(d);
            }
        }
        else if (TryToDouble(raw, out var single))
        {
            list.Add(single);
        }
        return list;
    }

    private static bool TryToDouble(object? raw, out double result)
    {
        result = 0.0;
        if (raw == null || raw is DBNull || raw is bool) return false;
        if (raw is double d)
        {
            if (double.IsNaN(d) || double.IsInfinity(d)) return false;
            result = d;
            return true;
        }
        if (raw is int i) { result = i; return true; }
        if (raw is long l) { result = l; return true; }
        if (raw is decimal m) { result = (double)m; return true; }
        if (raw is string str && double.TryParse(str, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed)
            && !double.IsNaN(parsed) && !double.IsInfinity(parsed))
        {
            result = parsed;
            return true;
        }
        return false;
    }

    private static InkCraftMetadata? ExtractMetadata(object chartObjRef)
    {
        dynamic co = chartObjRef;
        try
        {
            var alt = Convert.ToString(co.ShapeRange.AlternativeText) ?? string.Empty;
            return MetadataEnvelope.TryExtract(alt);
        }
        catch { return null; }
    }

    private static HashSet<int> GetAuxiliarySeriesIndices(InkCraftMetadata? meta)
    {
        var set = new HashSet<int>();
        if (meta == null) return set;
        foreach (var entry in meta.SeriesRoles)
        {
            if (AuxiliaryRoles.Contains(entry.Role)) set.Add(entry.Index);
        }
        return set;
    }

    private static int? FindFirstSeriesColor(object chartObj, int axisGroup, HashSet<int> auxIndices)
    {
        dynamic ch = chartObj;
        var count = SafeSeriesCount(chartObj);
        for (var i = 1; i <= count; i++)
        {
            if (auxIndices.Contains(i)) continue;
            try
            {
                dynamic s = ch.SeriesCollection(i);
                var grp = 1;
                try { grp = Convert.ToInt32(s.AxisGroup); } catch { grp = 1; }
                if (grp != axisGroup) continue;

                var st = 0;
                try { st = Convert.ToInt32(s.ChartType); } catch { st = SafeChartType(chartObj); }
                var preferLine = st is 4 or 63 or 64 or 65 or 66 or 67 or -4169 or 72 or 73 or 74 or 75;
                if (preferLine)
                {
                    try { if (Convert.ToInt32(s.Format.Line.Visible) != 0) return Convert.ToInt32(s.Format.Line.ForeColor.RGB); } catch { /* fallback */ }
                    try { if (Convert.ToInt32(s.Format.Fill.Visible) != 0) return Convert.ToInt32(s.Format.Fill.ForeColor.RGB); } catch { /* ignore */ }
                }
                else
                {
                    try { if (Convert.ToInt32(s.Format.Fill.Visible) != 0) return Convert.ToInt32(s.Format.Fill.ForeColor.RGB); } catch { /* fallback */ }
                    try { if (Convert.ToInt32(s.Format.Line.Visible) != 0) return Convert.ToInt32(s.Format.Line.ForeColor.RGB); } catch { /* ignore */ }
                }
            }
            catch { /* ignore */ }
        }
        return null;
    }

    private static void ApplyAxisColor(object chartObj, int axisGroup, int bgrColor)
    {
        dynamic ch = chartObj;
        dynamic ax = ch.Axes(XlValue, axisGroup);
        try { ax.TickLabels.Font.Color = bgrColor; } catch { /* ignore */ }
        try
        {
            ax.Format.Line.Visible = -1;
            ax.Format.Line.ForeColor.RGB = bgrColor;
        }
        catch { /* ignore */ }
        try
        {
            if (Convert.ToBoolean(ax.HasTitle))
            {
                ax.AxisTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = bgrColor;
            }
        }
        catch { /* ignore */ }
    }
}
