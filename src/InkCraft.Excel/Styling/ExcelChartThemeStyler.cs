using System;
using InkCraft.Core.Layout;
using InkCraft.Core.Metadata;
using InkCraft.Core.Styling;
using InkCraft.Excel.Poc2;

namespace InkCraft.Excel.Styling;

/// <summary>
/// Publication-grade chart typography, palette, gridline, and de-noising styler
/// aligned with shared/rules/themes.json (v0.1.0 spec §8.1).
/// </summary>
public static class ExcelChartThemeStyler
{
    public const string PrimaryZhFont = "微软雅黑";
    public const int DefaultWidthPt = 460;
    public const int DefaultHeightPt = 285;

    // ink_blue_orange default theme palette
    public static readonly int[] InkBlueOrangeSeries =
    {
        ExcelAuxAreaWriter.Rgb(0x1F, 0x77, 0xB4), // #1F77B4
        ExcelAuxAreaWriter.Rgb(0xFF, 0x7F, 0x0E), // #FF7F0E
        ExcelAuxAreaWriter.Rgb(0x2C, 0xA0, 0x2C), // #2CA02C
        ExcelAuxAreaWriter.Rgb(0x94, 0x67, 0xBD), // #9467BD
        ExcelAuxAreaWriter.Rgb(0x17, 0xBE, 0xCF), // #17BECF
        ExcelAuxAreaWriter.Rgb(0x8C, 0x56, 0x4B)  // #8C564B
    };

    public static readonly int TitleColor = ExcelAuxAreaWriter.Rgb(0x1F, 0x23, 0x28);     // #1F2328
    public static readonly int SubtitleColor = ExcelAuxAreaWriter.Rgb(0x65, 0x6D, 0x76);  // #656D76
    public static readonly int AxisTextColor = ExcelAuxAreaWriter.Rgb(0x42, 0x4A, 0x53);  // #424A53
    public static readonly int GridlineColor = ExcelAuxAreaWriter.Rgb(0xE5, 0xE5, 0xE5);  // #E5E5E5
    public static readonly int AxisLineColor = ExcelAuxAreaWriter.Rgb(0xD0, 0xD7, 0xDE);  // #D0D7DE
    public static readonly int CardBorderColor = ExcelAuxAreaWriter.Rgb(0xE5, 0xE7, 0xEB);// #E5E7EB
    public static readonly int AlertColor = ExcelAuxAreaWriter.Rgb(0xD6, 0x27, 0x28);     // #D62728
    public static readonly int MutedDark = ExcelAuxAreaWriter.Rgb(0x8B, 0x94, 0x9E);      // #8B949E

    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlPrimary = 1;
    private const int XlLegendPositionTop = -4160;
    private const int MsoLineDash = 4;

    public static void ApplyBaseStyle(dynamic chart, string title, float titleSizePt = 13.5f, bool showLegend = false)
    {
        // Clean card frame: subtle light border, pure white canvas
        try
        {
            chart.ChartArea.Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
            chart.ChartArea.Format.Line.Visible = 1;
            chart.ChartArea.Format.Line.ForeColor.RGB = CardBorderColor;
            chart.ChartArea.Format.Line.Weight = 0.75f;
        }
        catch { /* ignore */ }

        try
        {
            chart.PlotArea.Format.Fill.Visible = 0;
            chart.PlotArea.Format.Line.Visible = 0;
        }
        catch { /* ignore */ }

        // Global default font fallback on ChartArea
        try
        {
            chart.ChartArea.Format.TextFrame2.TextRange.Font.NameFarEast = PrimaryZhFont;
            chart.ChartArea.Format.TextFrame2.TextRange.Font.Name = PrimaryZhFont;
            chart.ChartArea.Format.TextFrame2.TextRange.Font.Size = 9;
            chart.ChartArea.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = AxisTextColor;
        }
        catch { /* ignore */ }

        // Title styling (14pt/13.5pt Bold #1F2328, Microsoft YaHei)
        chart.HasTitle = true;
        chart.ChartTitle.Text = title;
        try
        {
            chart.ChartTitle.Format.TextFrame2.TextRange.Font.NameFarEast = PrimaryZhFont;
            chart.ChartTitle.Format.TextFrame2.TextRange.Font.Name = PrimaryZhFont;
            chart.ChartTitle.Format.TextFrame2.TextRange.Font.Size = titleSizePt;
            chart.ChartTitle.Format.TextFrame2.TextRange.Font.Bold = -1; // msoTrue
            chart.ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = TitleColor;
        }
        catch
        {
            try
            {
                chart.ChartTitle.Font.Name = PrimaryZhFont;
                chart.ChartTitle.Font.Size = titleSizePt;
                chart.ChartTitle.Font.Bold = true;
                chart.ChartTitle.Font.Color = TitleColor;
            }
            catch { /* ignore */ }
        }

        // Legend styling (top, 9pt #424A53, no box border)
        chart.HasLegend = showLegend;
        if (showLegend)
        {
            try
            {
                chart.Legend.Position = XlLegendPositionTop;
                chart.Legend.Format.Line.Visible = 0;
                chart.Legend.Format.Fill.Visible = 0;
                chart.Legend.Format.TextFrame2.TextRange.Font.NameFarEast = PrimaryZhFont;
                chart.Legend.Format.TextFrame2.TextRange.Font.Name = PrimaryZhFont;
                chart.Legend.Format.TextFrame2.TextRange.Font.Size = 9;
                chart.Legend.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = AxisTextColor;
            }
            catch { /* ignore */ }
        }
    }

    public static void StyleAxis(
        dynamic chart,
        int axisType,
        int axisGroup = XlPrimary,
        bool showMajorGridlines = false,
        bool showAxisLine = true,
        string? axisTitle = null,
        string? numberFormat = null)
    {
        try
        {
            dynamic axis = chart.Axes(axisType, axisGroup);
            axis.MajorTickMark = -4142; // xlTickMarkNone for crisp publication aesthetic
            axis.MinorTickMark = -4142;

            try
            {
                axis.TickLabels.Font.Name = PrimaryZhFont;
                axis.TickLabels.Font.Size = 9;
                axis.TickLabels.Font.Color = AxisTextColor;
            }
            catch { /* ignore */ }

            if (!string.IsNullOrEmpty(numberFormat))
            {
                axis.TickLabels.NumberFormat = numberFormat;
            }

            if (showAxisLine)
            {
                axis.Format.Line.Visible = 1;
                axis.Format.Line.ForeColor.RGB = AxisLineColor;
                axis.Format.Line.Weight = 0.75f;
            }
            else
            {
                axis.Format.Line.Visible = 0;
            }

            axis.HasMajorGridlines = showMajorGridlines;
            if (showMajorGridlines)
            {
                axis.MajorGridlines.Format.Line.Visible = 1;
                axis.MajorGridlines.Format.Line.ForeColor.RGB = GridlineColor;
                axis.MajorGridlines.Format.Line.Weight = 0.75f;
                axis.MajorGridlines.Format.Line.DashStyle = MsoLineDash;
            }

            if (!string.IsNullOrEmpty(axisTitle))
            {
                axis.HasTitle = true;
                axis.AxisTitle.Text = axisTitle;
                axis.AxisTitle.Format.TextFrame2.TextRange.Font.NameFarEast = PrimaryZhFont;
                axis.AxisTitle.Format.TextFrame2.TextRange.Font.Name = PrimaryZhFont;
                axis.AxisTitle.Format.TextFrame2.TextRange.Font.Size = 9;
                axis.AxisTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = SubtitleColor;
            }
        }
        catch { /* ignore for axis-less chart types like Pie/Doughnut */ }
    }

    public static void StyleDataLabels(dynamic series, string? numberFormat = null, int? position = null, int? textColor = null)
    {
        try
        {
            series.HasDataLabels = true;
            dynamic dl = series.DataLabels;
            if (position.HasValue) dl.Position = position.Value;
            if (!string.IsNullOrEmpty(numberFormat)) dl.NumberFormat = numberFormat;
            dl.Format.TextFrame2.TextRange.Font.NameFarEast = PrimaryZhFont;
            dl.Format.TextFrame2.TextRange.Font.Name = PrimaryZhFont;
            dl.Format.TextFrame2.TextRange.Font.Size = 9;
            dl.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = textColor ?? AxisTextColor;
        }
        catch { /* ignore */ }
    }

    public static void StyleWorksheetCanvas(dynamic sheet)
    {
        try
        {
            sheet.Cells.Font.Name = PrimaryZhFont;
            sheet.Cells.Font.Size = 9.5;
        }
        catch { /* ignore */ }
    }

    /// <summary>
    /// Role-aware theme switcher & preset resizer: recolors only primary/accent/outlier series,
    /// strictly protecting transparentSpacer, thresholdBand, referenceLine, and labelHelper.
    /// Preserves user's existing chart title.
    /// </summary>
    public static void RestyleChart(dynamic chartObject, InkCraftMetadata meta, string themeId, string? canvasPresetId = null)
    {
        var theme = ThemeRegistry.GetTheme(themeId);
        dynamic ch = chartObject.Chart;

        if (!string.IsNullOrWhiteSpace(canvasPresetId))
        {
            var preset = CanvasLayoutEngine.GetPreset(canvasPresetId);
            try
            {
                chartObject.Width = preset.WidthPt;
                chartObject.Height = preset.HeightPt;
            }
            catch { /* ignore */ }
        }

        // Preserve user title text while enforcing publication typography
        string existingTitle = string.Empty;
        try
        {
            if (Convert.ToBoolean(ch.HasTitle))
            {
                existingTitle = Convert.ToString(ch.ChartTitle.Text) ?? string.Empty;
            }
        }
        catch { /* ignore */ }

        if (!string.IsNullOrEmpty(existingTitle))
        {
            ApplyBaseStyle(ch, existingTitle, 13.5f, showLegend: TryHasLegend(ch));
        }

        var seriesCount = 0;
        try { seriesCount = Convert.ToInt32(ch.SeriesCollection().Count); } catch { /* ignore */ }

        var primaryIdx = 0;
        foreach (var roleEntry in meta.SeriesRoles)
        {
            if (roleEntry.Index < 1 || roleEntry.Index > seriesCount) continue;
            dynamic ser = ch.SeriesCollection(roleEntry.Index);

            switch (roleEntry.Role)
            {
                case "transparentSpacer":
                    try
                    {
                        ser.Format.Fill.Visible = 0;
                        ser.Format.Line.Visible = 0;
                    }
                    catch { /* ignore */ }
                    break;

                case "thresholdBand":
                case "referenceLine":
                    // Semantic bands & reference connectors are strictly preserved
                    break;

                case "labelHelper":
                    try { ser.MarkerStyle = -4142; } catch { /* ignore */ }
                    break;

                case "primary":
                {
                    if (string.Equals(meta.ChartType, "gauge", StringComparison.OrdinalIgnoreCase))
                    {
                        // Gauge pointer pie series: color ONLY needle slice Points(2); NEVER touch series-level fill/line (keeps Points 1 & 3 invisible!)
                        try
                        {
                            ser.Points(1).Format.Fill.Visible = 0;
                            ser.Points(1).Format.Line.Visible = 0;
                            ser.Points(2).Format.Fill.ForeColor.RGB = TitleColor;
                            ser.Points(2).Format.Line.Visible = 0;
                            ser.Points(3).Format.Fill.Visible = 0;
                            ser.Points(3).Format.Line.Visible = 0;
                        }
                        catch { /* ignore */ }
                        break;
                    }
                    if (string.Equals(meta.ChartType, "dumbbell", StringComparison.OrdinalIgnoreCase))
                    {
                        // Preserve hollow white ring fill on Pre series
                        try
                        {
                            ser.MarkerForegroundColor = theme.SeriesRgb[0];
                            ser.MarkerBackgroundColor = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
                        }
                        catch { /* ignore */ }
                        break;
                    }
                    if (string.Equals(meta.ChartType, "boxplot", StringComparison.OrdinalIgnoreCase))
                    {
                        // Keep unified primary box hue across lower & upper box halves
                        ApplySeriesColor(ser, theme.SeriesRgb[0], isAccentOrMarkerOnly: false);
                        break;
                    }
                    var color = theme.SeriesRgb[primaryIdx % theme.SeriesRgb.Length];
                    primaryIdx++;
                    ApplySeriesColor(ser, color, isAccentOrMarkerOnly: false);
                    break;
                }

                case "accent":
                {
                    var color = theme.AccentRgb.Length > 1 ? theme.AccentRgb[1] : theme.SeriesRgb[0];
                    ApplySeriesColor(ser, color, isAccentOrMarkerOnly: false);
                    break;
                }

                case "outlier":
                    ApplySeriesColor(ser, theme.AlertRgb, isAccentOrMarkerOnly: true);
                    break;
            }
        }
    }

    private static bool TryHasLegend(dynamic chart)
    {
        try { return Convert.ToBoolean(chart.HasLegend); } catch { return false; }
    }

    private static void ApplySeriesColor(dynamic ser, int bgrColor, bool isAccentOrMarkerOnly)
    {
        try
        {
            if (!isAccentOrMarkerOnly)
            {
                ser.Format.Fill.ForeColor.RGB = bgrColor;
                ser.Format.Line.ForeColor.RGB = bgrColor;
            }
            ser.MarkerForegroundColor = bgrColor;
            ser.MarkerBackgroundColor = bgrColor;
        }
        catch { /* ignore for series types without markers/fill */ }
    }
}
