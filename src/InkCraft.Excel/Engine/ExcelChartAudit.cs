using System;
using System.Collections.Generic;
using InkCraft.Core.Metadata;
using InkCraft.Core.Styling;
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

    public static ChartAuditReport Audit(dynamic chart)
    {
        var report = new ChartAuditReport();

        // 1. Typography (微软雅黑)
        var fontOk = false;
        try
        {
            var titleFont = Convert.ToString(chart.ChartTitle.Format.TextFrame2.TextRange.Font.NameFarEast)
                ?? Convert.ToString(chart.ChartTitle.Format.TextFrame2.TextRange.Font.Name)
                ?? string.Empty;
            fontOk = titleFont.IndexOf(ExcelChartThemeStyler.PrimaryZhFont, StringComparison.OrdinalIgnoreCase) >= 0;
        }
        catch { /* ignore */ }
        report.Items.Add(new ChartAuditItem
        {
            Id = "typography",
            Label = "字体规范（微软雅黑）",
            Passed = fontOk,
            Detail = fontOk ? "已采用出版级中文字体" : "标题或全局未使用微软雅黑"
        });

        // 2. Title presence & bold hierarchy
        var titleOk = false;
        try { titleOk = Convert.ToBoolean(chart.HasTitle) && Convert.ToInt32(chart.ChartTitle.Format.TextFrame2.TextRange.Font.Bold) != 0; } catch { /* ignore */ }
        report.Items.Add(new ChartAuditItem
        {
            Id = "title_hierarchy",
            Label = "标题层级（加粗主标题）",
            Passed = titleOk,
            Detail = titleOk ? "标题层级清晰" : "缺少主标题或未加粗"
        });

        // 3. Plot area denoising (no heavy border/fill)
        var plotOk = false;
        try { plotOk = Convert.ToInt32(chart.PlotArea.Format.Line.Visible) == 0; } catch { plotOk = true; }
        report.Items.Add(new ChartAuditItem
        {
            Id = "plot_denoise",
            Label = "绘图区去噪（无多余外框）",
            Passed = plotOk,
            Detail = plotOk ? "绘图区清爽无冗余框线" : "绘图区存在默认边框"
        });

        // 4. Gridlines (subtle dashed #E5E5E5)
        var gridOk = false;
        try
        {
            dynamic valAx = chart.Axes(XlValue, XlPrimary);
            if (!Convert.ToBoolean(valAx.HasMajorGridlines))
            {
                gridOk = true;
            }
            else
            {
                var dash = Convert.ToInt32(valAx.MajorGridlines.Format.Line.DashStyle);
                var rgb = Convert.ToInt32(valAx.MajorGridlines.Format.Line.ForeColor.RGB);
                gridOk = dash == 4 && rgb == ExcelChartThemeStyler.GridlineColor;
            }
        }
        catch { gridOk = true; }
        report.Items.Add(new ChartAuditItem
        {
            Id = "gridlines",
            Label = "网格线弱化（浅灰虚线）",
            Passed = gridOk,
            Detail = gridOk ? "网格线已弱化处理" : "网格线仍为默认实线或过深"
        });

        // 5. Legend hygiene (top or hidden for single series)
        var legendOk = true;
        try
        {
            var hasLegend = Convert.ToBoolean(chart.HasLegend);
            var sCount = Convert.ToInt32(chart.SeriesCollection().Count);
            if (hasLegend)
            {
                var pos = Convert.ToInt32(chart.Legend.Position);
                legendOk = sCount > 1 && pos == -4160;
            }
        }
        catch { /* ignore */ }
        report.Items.Add(new ChartAuditItem
        {
            Id = "legend_hygiene",
            Label = "图例精简（单系列隐藏/顶部居中）",
            Passed = legendOk,
            Detail = legendOk ? "图例布局合理" : "单系列存在冗余图例或未置顶"
        });

        // 6. Clean axis tick marks
        var axisOk = false;
        try
        {
            var tick = Convert.ToInt32(chart.Axes(XlCategory, XlPrimary).MajorTickMark);
            axisOk = tick == -4142;
        }
        catch { axisOk = true; }
        report.Items.Add(new ChartAuditItem
        {
            Id = "axis_ticks",
            Label = "坐标轴清爽（去除杂乱刻度线）",
            Passed = axisOk,
            Detail = axisOk ? "坐标轴样式清爽" : "坐标轴保留默认突出刻度短线"
        });

        return report;
    }

    public static void ApplyOneClickPolish(dynamic chartObject, string themeId = "ink_blue_orange", InkCraftMetadata? existingMeta = null)
    {
        // Critical #1: Always auto-extract InkCraft metadata if caller omitted it so seriesRoles are NEVER violated!
        if (existingMeta == null)
        {
            try
            {
                string alt = Convert.ToString(chartObject.ShapeRange.AlternativeText) ?? string.Empty;
                existingMeta = MetadataEnvelope.TryExtract(alt);
            }
            catch { /* ignore */ }
        }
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
