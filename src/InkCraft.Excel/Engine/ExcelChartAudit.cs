using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;
using InkCraft.Core.Schemas;
using InkCraft.Core.Styling;
using InkCraft.Excel.Metadata;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Engine;

public sealed class ChartAuditItem
{
    public string Id { get; set; } = string.Empty;
    public string Label { get; set; } = string.Empty;
    public bool Passed { get; set; }
    public string Detail { get; set; } = string.Empty;
}

public sealed class ChartAuditReport
{
    public List<ChartAuditItem> Items { get; } = new();
    public int PassCount => Items.FindAll(i => i.Passed).Count;
}

public static class ExcelChartAudit
{
    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlPrimary = 1;

    // Rule 4 eligible chart families: 2D Line (4, 65), Clustered Column (51), Clustered Bar (57)
    private static readonly HashSet<int> DirectLabelEligibleTypes = new() { 4, 65, 51, 57 };
    private static readonly HashSet<int> AreaChartTypes = new() { 1, 76, 77 };

    /// <summary>
    /// Audits chart against the 6 Golden Rules declared in shared/rules/audit-rules.json (§5.4).
    /// </summary>
    public static ChartAuditReport Audit(dynamic chart)
    {
        var report = new ChartAuditReport();

        // Rule 1: 结论前置的标题 (non-empty, bold, and NOT default placeholder like 图表标题/Chart Title)
        var titleOk = false;
        var titleDetail = "缺少结论式主标题或仍为默认占位文本，建议改为结论前置标题（绝不自动覆盖原内容）";
        try
        {
            var hasTitle = Convert.ToBoolean(chart.HasTitle);
            var text = hasTitle ? Convert.ToString(chart.ChartTitle.Text) ?? string.Empty : string.Empty;
            var bold = hasTitle && Convert.ToInt32(chart.ChartTitle.Format.TextFrame2.TextRange.Font.Bold) != 0;
            var isPlaceholder = ChartSchemaCatalog.IsPlaceholderTitle(text);
            titleOk = hasTitle && bold && !isPlaceholder;
            if (titleOk) titleDetail = "已配置加粗结论式标题";
            else if (hasTitle && isPlaceholder) titleDetail = $"当前标题「{text}」为默认占位符，建议改写为结论前置标题";
            else if (hasTitle && !bold) titleDetail = "主标题未加粗，建议强化视觉层级";
        }
        catch { /* ignore */ }
        report.Items.Add(new ChartAuditItem
        {
            Id = "rule_1_title_conclusion",
            Label = "规则 1 · 结论前置标题",
            Passed = titleOk,
            Detail = titleDetail
        });

        // Rule 2: 最大化数据墨水比 (no plot border + subtle dashed #E5E5E5 gridlines)
        var plotOk = true;
        var gridOk = true;
        try { plotOk = Convert.ToInt32(chart.PlotArea.Format.Line.Visible) == 0; } catch { plotOk = true; }
        try
        {
            dynamic valAx = chart.Axes(XlValue, XlPrimary);
            if (Convert.ToBoolean(valAx.HasMajorGridlines))
            {
                var dash = Convert.ToInt32(valAx.MajorGridlines.Format.Line.DashStyle);
                var rgb = Convert.ToInt32(valAx.MajorGridlines.Format.Line.ForeColor.RGB);
                gridOk = dash == 4 && rgb == ExcelChartThemeStyler.GridlineColor;
            }
        }
        catch { gridOk = true; }
        var inkOk = plotOk && gridOk;
        report.Items.Add(new ChartAuditItem
        {
            Id = "rule_2_data_ink_denoise",
            Label = "规则 2 · 数据墨水比去噪",
            Passed = inkOk,
            Detail = inkOk ? "绘图区无冗余外框且网格线已淡雅虚线弱化" : "存在多余绘图区边框或深色实线网格，建议执行样式提纯"
        });

        // Rule 3: 色彩克制与出版级字体层级
        var fontOk = false;
        var axisTickOk = true;
        try
        {
            var titleFont = Convert.ToString(chart.ChartTitle.Format.TextFrame2.TextRange.Font.NameFarEast)
                ?? Convert.ToString(chart.ChartTitle.Format.TextFrame2.TextRange.Font.Name)
                ?? string.Empty;
            fontOk = titleFont.IndexOf(ExcelChartThemeStyler.PrimaryZhFont, StringComparison.OrdinalIgnoreCase) >= 0 ||
                     titleFont.IndexOf("YaHei", StringComparison.OrdinalIgnoreCase) >= 0;
        }
        catch { /* ignore */ }
        try { axisTickOk = Convert.ToInt32(chart.Axes(XlCategory, XlPrimary).MajorTickMark) == -4142; } catch { axisTickOk = true; }
        var colorFontOk = fontOk && axisTickOk;
        report.Items.Add(new ChartAuditItem
        {
            Id = "rule_3_semantic_color",
            Label = "规则 3 · 色彩与字体规范",
            Passed = colorFontOk,
            Detail = colorFontOk ? "已采用出版级无衬线字体与清爽坐标轴" : "字体或坐标轴刻度未统一规范，建议套用出版级主题"
        });

        // Rule 4: 直接标注优于图例 (single series hides legend; multi-series <= 3 eligible for direct labels)
        var legendOk = true;
        var legendDetail = "图例布局合理";
        try
        {
            var hasLegend = Convert.ToBoolean(chart.HasLegend);
            var sCount = Convert.ToInt32(chart.SeriesCollection().Count);
            if (hasLegend)
            {
                var pos = Convert.ToInt32(chart.Legend.Position);
                legendOk = sCount > 1 && pos == -4160;
                if (!legendOk) legendDetail = sCount <= 1 ? "单系列存在冗余图例，建议隐藏并直接标注" : "图例未置于顶部或可改用直接标注";
            }
        }
        catch { /* ignore */ }
        report.Items.Add(new ChartAuditItem
        {
            Id = "rule_4_direct_label",
            Label = "规则 4 · 直接标注优于图例",
            Passed = legendOk,
            Detail = legendDetail
        });

        // Rule 5: 数字格式化减负 (Value axis max >= 10,000 without K/M/万 format triggers suggestion)
        var scaleOk = true;
        var scaleDetail = "数值量级清晰易读";
        try
        {
            dynamic valAx = chart.Axes(XlValue, XlPrimary);
            var maxVal = Convert.ToDouble(valAx.MaximumScale);
            var fmt = Convert.ToString(valAx.TickLabels.NumberFormat) ?? string.Empty;
            var hasScaleFmt = fmt.IndexOf("\"K\"", StringComparison.OrdinalIgnoreCase) >= 0 ||
                              fmt.IndexOf("\"M\"", StringComparison.OrdinalIgnoreCase) >= 0 ||
                              fmt.Contains("万");
            if (Math.Abs(maxVal) >= ChartSchemaCatalog.GetLargeAxisThreshold() && !hasScaleFmt)
            {
                scaleOk = false;
                scaleDetail = $"纵轴极大值达 {maxVal:N0}（≥ 10,000），建议点击「量级缩写」套用 K / M 或中文“万”缩放列";
            }
        }
        catch { scaleOk = true; }
        report.Items.Add(new ChartAuditItem
        {
            Id = "rule_5_number_scale",
            Label = "规则 5 · 数字格式化减负",
            Passed = scaleOk,
            Detail = scaleDetail
        });

        // Rule 6: 跨端交付防变形 (clean frameless or subtle <=1pt border outer chart area ready for EMF / 300 DPI PNG)
        var exportReady = true;
        try
        {
            var vis = Convert.ToInt32(chart.ChartArea.Format.Line.Visible);
            var w = 0.0;
            try { w = Convert.ToDouble(chart.ChartArea.Format.Line.Weight); } catch { /* ignore */ }
            exportReady = vis == 0 || (w > 0 && w <= 1.0);
        }
        catch { exportReady = true; }
        report.Items.Add(new ChartAuditItem
        {
            Id = "rule_6_export_delivery",
            Label = "规则 6 · 跨端交付防变形",
            Passed = exportReady,
            Detail = exportReady ? "画布已去重框，可直接点击下方「导出高清图片」输出 300 DPI / EMF" : "外框线仍开启，建议先样式提纯再通过高清导出管线交付"
        });

        return report;
    }

    /// <summary>
    /// §5.4 Rule 4 Semi-Auto Direct Labeling:
    /// For 2D Line / Clustered Column / Clustered Bar with &lt;= 3 non-auxiliary series, attaches direct labels
    /// (end-point series name on Line; value labels on Column/Bar) and hides redundant legend.
    /// Area charts and &gt;3 series are never auto-cluttered.
    /// </summary>
    public static EngineActionResult ApplyDirectLabels(dynamic wb, dynamic sheet, dynamic chartObject)
    {
        InkCraftMetadata? meta = ExcelMetadataPersistence.TryReadMetadata((object)wb, (object)chartObject);
        if (meta != null && string.Equals(meta.ObjectModel, "RangeVisual", StringComparison.OrdinalIgnoreCase))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.UnsupportedObjectType, Message = "区域微图（华夫饼）不支持直接标注。" };
        }

        dynamic ch = chartObject.Chart;
        var chartType = 0;
        try { chartType = Convert.ToInt32(ch.ChartType); } catch { /* ignore */ }

        if (AreaChartTypes.Contains(chartType) || !DirectLabelEligibleTypes.Contains(chartType))
        {
            return new EngineActionResult
            {
                Success = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "面积图或当前复杂图类不做自动直接标注以防文字重叠，建议保留顶部精简图例。"
            };
        }

        var protectedIndices = new HashSet<int>();
        if (meta != null)
        {
            foreach (var r in meta.SeriesRoles)
            {
                if (r.Role is "transparentSpacer" or "thresholdBand" or "referenceLine" or "labelHelper" or "outlier")
                    protectedIndices.Add(r.Index);
            }
        }

        var totalSeries = 0;
        try { totalSeries = Convert.ToInt32(ch.SeriesCollection().Count); } catch { /* ignore */ }
        var dataSeries = new List<int>();
        for (var i = 1; i <= totalSeries; i++)
        {
            if (!protectedIndices.Contains(i)) dataSeries.Add(i);
        }

        var maxAllowed = ChartSchemaCatalog.GetDirectLabelMaxSeries();
        if (dataSeries.Count == 0 || dataSeries.Count > maxAllowed)
        {
            return new EngineActionResult
            {
                Success = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = $"当前非辅助系列数为 {dataSeries.Count}（超过规则 4 上限 {maxAllowed}），为防标签拥挤遮挡，建议保持顶部图例或改用面板图。"
            };
        }

        ExcelStyleRollbackManager.CaptureBeforeMutation(wb, sheet, chartObject);
        var isLine = chartType is 4 or 65;

        foreach (var idx in dataSeries)
        {
            try
            {
                dynamic ser = ch.SeriesCollection(idx);
                if (isLine)
                {
                    ser.HasDataLabels = false;
                    var ptCount = Convert.ToInt32(ser.Points().Count);
                    if (ptCount > 0)
                    {
                        dynamic lastPt = ser.Points(ptCount);
                        lastPt.HasDataLabel = true;
                        lastPt.DataLabel.ShowSeriesName = true;
                        lastPt.DataLabel.ShowValue = true;
                        lastPt.DataLabel.Separator = " ";
                    }
                }
                else
                {
                    ExcelChartThemeStyler.StyleDataLabels(ser, position: 2);
                }
            }
            catch { /* ignore */ }
        }

        try { ch.HasLegend = false; } catch { /* ignore */ }
        return new EngineActionResult
        {
            Success = true,
            Message = isLine
                ? $"已为 {dataSeries.Count} 条折线在末点直接挂载系列名与数值并隐藏冗余图例（支持撤销样式）。"
                : $"已为 {dataSeries.Count} 组柱/条形系列开启直接数值标注并隐藏冗余图例（支持撤销样式）。"
        };
    }

    public static void ApplyOneClickPolish(dynamic chartObject, string themeId = "fluent_modern", InkCraftMetadata? existingMeta = null)
    {
        existingMeta ??= ExcelMetadataPersistence.TryReadMetadata(null, chartObject);
        if (existingMeta != null && string.Equals(existingMeta.ObjectModel, "RangeVisual", StringComparison.OrdinalIgnoreCase))
        {
            return;
        }

        var state = ExcelChartStatePreserver.Capture(chartObject);
        dynamic ch = chartObject.Chart;

        var title = string.IsNullOrWhiteSpace(state.TitleText) ? "数据分析图表" : state.TitleText;
        var sCount = 0;
        try { sCount = Convert.ToInt32(ch.SeriesCollection().Count); } catch { /* ignore */ }
        var showLegend = sCount > 1 && TryHasLegend(ch);

        ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);

        if (existingMeta != null)
        {
            ExcelChartThemeStyler.RestyleChart(chartObject, existingMeta, themeId);
        }
        else
        {
            var theme = ThemeRegistry.GetTheme(themeId);
            for (var i = 1; i <= sCount; i++)
            {
                try
                {
                    dynamic ser = ch.SeriesCollection(i);
                    var color = theme.SeriesRgb[(i - 1) % theme.SeriesRgb.Length];
                    ser.Format.Fill.ForeColor.RGB = color;
                    ser.Format.Line.ForeColor.RGB = color;
                }
                catch { /* ignore */ }
            }
        }

        ExcelChartStatePreserver.Restore(chartObject, state);
    }

    private static bool TryHasLegend(dynamic ch)
    {
        try { return Convert.ToBoolean(ch.HasLegend); } catch { return false; }
    }
}
