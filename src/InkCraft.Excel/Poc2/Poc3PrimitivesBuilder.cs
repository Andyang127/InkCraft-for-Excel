using System;
using System.Collections.Generic;
using InkCraft.Core.Metadata;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Poc2;

public static class Poc3PrimitivesBuilder
{
    private const int XlBarClustered = 57;
    private const int XlXYScatter = -4169;
    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlPrimary = 1;
    private const int XlTickLabelPositionNextToAxis = 4;
    private const int XlTickLabelPositionNone = -4142;
    private const int XlErrorBarDirectionX = -4168;
    private const int XlErrorBarIncludeBoth = 1;
    private const int XlErrorBarTypeCustom = -4114;
    private const int XlNoCap = 2;
    private const int XlColumns = 2;
    private const int XlMarkerStyleCircle = 8;
    private const int XlMarkerStyleNone = -4142;
    private const int XlLabelPositionLeft = -4131;
    private const int XlLabelPositionOutsideEnd = 2;

    public static string BuildPoc3DemoSheet(dynamic wb)
    {
        dynamic ws = ExcelAuxAreaWriter.RecreateDemoSheet(wb, "PoC3_原语与格式验证");
        ExcelChartThemeStyler.StyleWorksheetCanvas(ws);
        var sheetName = Convert.ToString(ws.Name) ?? "PoC3_原语与格式验证";

        // 1. Dumbbell (Scatter + Range-ref custom horizontal error bars + Value-from-Cells labelHelper)
        var dumbMatrix = new object[,]
        {
            { "项目", "Y索引", "前期值", "后期值", "正误差", "负误差", "标签X" },
            { "华东", 1, 120000, 165000, 45000, 0, 0 },
            { "华北", 2, 180000, 145000, 0, 35000, 0 },
            { "华南", 3, 95000, 140000, 45000, 0, 0 }
        };
        var aux1 = ExcelAuxAreaWriter.AllocateAndWrite(ws, 1, 1, dumbMatrix, "dumbbell_poc3", "实时公式", "IC_POC3_DUMB");
        // Live L2 formulas: positive & negative horizontal deltas update automatically when Pre/Post values change!
        var deltaFormulas = new object[3, 2];
        for (var i = 0; i < 3; i++)
        {
            var r = aux1.StartRow + 1 + i;
            deltaFormulas[i, 0] = $"=MAX(0,D{r}-C{r})";
            deltaFormulas[i, 1] = $"=MAX(0,C{r}-D{r})";
        }
        ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 4], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 5]].Formula = deltaFormulas;
        try
        {
            ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 2], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 5]].NumberFormat = "#,##0";
        }
        catch { /* ignore */ }

        dynamic dumbObj = ws.ChartObjects().Add(520, 16, ExcelChartThemeStyler.DefaultWidthPt, ExcelChartThemeStyler.DefaultHeightPt);
        dynamic dumbChart = dumbObj.Chart;
        dumbChart.ChartType = XlXYScatter;
        ExcelChartThemeStyler.ApplyBaseStyle(dumbChart, "PoC-3 哑铃图（区域误差线 · 单元格标签 · K 单位）", 13.5f, showLegend: true);

        // Series 1: Pre values with custom horizontal error bar (NO cap -> clean dumbbell connector!)
        dynamic sPre = dumbChart.SeriesCollection().NewSeries();
        sPre.Name = "前期值";
        sPre.XValues = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 2], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 2]];
        sPre.Values = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 1], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 1]];
        dynamic plusRng = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 4], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 4]];
        dynamic minusRng = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 5], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 5]];
        sPre.ErrorBar(XlErrorBarDirectionX, XlErrorBarIncludeBoth, XlErrorBarTypeCustom, plusRng, minusRng);
        try
        {
            sPre.MarkerStyle = XlMarkerStyleCircle;
            sPre.MarkerSize = 8;
            sPre.MarkerForegroundColor = ExcelChartThemeStyler.InkBlueOrangeSeries[0];
            sPre.MarkerBackgroundColor = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
            sPre.ErrorBars.EndStyle = XlNoCap;
            sPre.ErrorBars.Format.Line.ForeColor.RGB = ExcelChartThemeStyler.MutedDark;
            sPre.ErrorBars.Format.Line.Weight = 2.0f;
        }
        catch { /* ignore */ }

        // Series 2: Post values (accent orange)
        dynamic sPost = dumbChart.SeriesCollection().NewSeries();
        sPost.Name = "后期值";
        sPost.XValues = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 3], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 3]];
        sPost.Values = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 1], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 1]];
        try
        {
            sPost.MarkerStyle = XlMarkerStyleCircle;
            sPost.MarkerSize = 9;
            sPost.MarkerForegroundColor = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
            sPost.MarkerBackgroundColor = ExcelChartThemeStyler.InkBlueOrangeSeries[1];
        }
        catch { /* ignore */ }

        // Series 3: labelHelper (Value from Cells on X=0, positioned left)
        dynamic sLabel = dumbChart.SeriesCollection().NewSeries();
        sLabel.Name = "分类标签辅助";
        sLabel.XValues = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 6], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 6]];
        sLabel.Values = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 1], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 1]];
        sLabel.MarkerStyle = XlMarkerStyleNone;
        sLabel.HasDataLabels = true;
        dynamic catRange = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol], ws.Cells[aux1.StartRow + 3, aux1.StartCol]];
        sLabel.DataLabels.Format.TextFrame2.TextRange.InsertChartField(7, catRange.Address(External: true)); // msoChartFieldRange = 7
        sLabel.DataLabels.ShowValue = false;
        sLabel.DataLabels.ShowRange = true;
        try
        {
            sLabel.DataLabels.Position = XlLabelPositionLeft;
            sLabel.DataLabels.Format.TextFrame2.TextRange.Font.NameFarEast = ExcelChartThemeStyler.PrimaryZhFont;
            sLabel.DataLabels.Format.TextFrame2.TextRange.Font.Name = ExcelChartThemeStyler.PrimaryZhFont;
            sLabel.DataLabels.Format.TextFrame2.TextRange.Font.Size = 9.5f;
            sLabel.DataLabels.Format.TextFrame2.TextRange.Font.Bold = -1;
            sLabel.DataLabels.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = ExcelChartThemeStyler.TitleColor;
            // Remove helper series from legend so only 前期值 & 后期值 appear
            dumbChart.Legend.LegendEntries(3).Delete();
        }
        catch { /* ignore */ }

        // Spec §5.3 #2: Hide numeric Y axis ticks/line/gridlines, center rows [0.4, 3.6], K format on X axis
        ExcelChartThemeStyler.StyleAxis(dumbChart, XlCategory, XlPrimary, showMajorGridlines: true, showAxisLine: true, numberFormat: "0.0,\"K\"");
        ExcelChartThemeStyler.StyleAxis(dumbChart, XlValue, XlPrimary, showMajorGridlines: false, showAxisLine: false);
        try
        {
            dumbChart.Axes(XlCategory).MinimumScale = 0;
            dumbChart.Axes(XlValue).MinimumScale = 0.4;
            dumbChart.Axes(XlValue).MaximumScale = 3.6;
            dumbChart.Axes(XlValue).TickLabelPosition = XlTickLabelPositionNone;
        }
        catch { /* ignore */ }

        ExcelAuxAreaWriter.AttachMetadata(
            dumbObj,
            "IC_POC3_DUMB",
            "Chart",
            "dumbbell",
            sheetName,
            aux1.Address,
            aux1,
            "liveFormula",
            new List<SeriesRoleEntry>
            {
                new() { Index = 1, Role = "primary" },
                new() { Index = 2, Role = "accent" },
                new() { Index = 3, Role = "labelHelper" }
            });

        // 2. Reversed Bar Chart (ReversePlotOrder=True + xlValue kept at NextToAxis -> TOP, plus M format)
        var barMatrix = new object[,]
        {
            { "区域", "年销售额" },
            { "Top 1 华东", 12500000 },
            { "Top 2 华南", 9800000 },
            { "Top 3 华北", 7400000 }
        };
        var aux2 = ExcelAuxAreaWriter.AllocateAndWrite(ws, 10, 1, barMatrix, "bar_reverse_poc3", "实时公式", "IC_POC3_BAR");
        try
        {
            ws.Range[ws.Cells[aux2.StartRow + 1, aux2.StartCol + 1], ws.Cells[aux2.StartRow + 3, aux2.StartCol + 1]].NumberFormat = "#,##0";
        }
        catch { /* ignore */ }

        dynamic barObj = ws.ChartObjects().Add(520, 318, ExcelChartThemeStyler.DefaultWidthPt, ExcelChartThemeStyler.DefaultHeightPt);
        dynamic barChart = barObj.Chart;
        barChart.ChartType = XlBarClustered;
        barChart.SetSourceData(
            ws.Range[ws.Cells[aux2.StartRow, aux2.StartCol], ws.Cells[aux2.StartRow + 3, aux2.StartCol + 1]],
            XlColumns);
        barChart.ChartGroups(1).GapWidth = 65;

        ExcelChartThemeStyler.ApplyBaseStyle(barChart, "PoC-3 条形逆序（数值轴置顶 · M 单位格式）", 13.5f, showLegend: false);
        ExcelChartThemeStyler.StyleAxis(barChart, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(barChart, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, numberFormat: "0.0,,\"M\"");

        // Spec §5.1 critical rule: ReversePlotOrder=True + NextToAxis (NEVER High!)
        barChart.Axes(XlCategory).ReversePlotOrder = true;
        barChart.Axes(XlValue).TickLabelPosition = XlTickLabelPositionNextToAxis;

        dynamic sBar = barChart.SeriesCollection(1);
        sBar.Format.Fill.ForeColor.RGB = ExcelChartThemeStyler.InkBlueOrangeSeries[0];
        sBar.Format.Line.Visible = 0;
        ExcelChartThemeStyler.StyleDataLabels(sBar, numberFormat: "0.0,,\"M\"", position: XlLabelPositionOutsideEnd);

        ExcelAuxAreaWriter.AttachMetadata(
            barObj,
            "IC_POC3_BAR",
            "Chart",
            "bar_reverse",
            sheetName,
            aux2.Address,
            aux2,
            "liveFormula",
            new List<SeriesRoleEntry> { new() { Index = 1, Role = "primary" } });

        try
        {
            ws.Columns["A:G"].ColumnWidth = 11.5;
            ws.Columns["A"].ColumnWidth = 13;
            ws.Activate();
        }
        catch { /* ignore */ }

        return $"PoC-3 已在工作表「{sheetName}」生成出版级样板：哑铃图（隐藏数值Y轴 + 无端帽误差连线 + K 单位）+ 条形逆序置顶（M 单位 + 数据标签）。";
    }
}
