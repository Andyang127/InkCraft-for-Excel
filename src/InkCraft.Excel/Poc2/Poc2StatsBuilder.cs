using System;
using System.Collections.Generic;
using InkCraft.Core.Charts;
using InkCraft.Core.Formula;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Poc2;

public static class Poc2StatsBuilder
{
    private const int XlColumnClustered = 51;
    private const int XlColumnStacked = 52;
    private const int XlXYScatter = -4169;
    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlPrimary = 1;
    private const int XlErrorBarDirectionY = 1;
    private const int XlErrorBarIncludePlus = 2;
    private const int XlErrorBarIncludeMinus = 3;
    private const int XlErrorBarTypeCustom = -4114;
    private const int XlColumns = 2;
    private const int XlLabelPositionOutsideEnd = 2;
    private const int XlMarkerStyleDiamond = 2;
    private const int XlMarkerStyleCircle = 8;

    public static string BuildPoc2DemoSheet(dynamic wb)
    {
        dynamic ws = ExcelAuxAreaWriter.RecreateDemoSheet(wb, "PoC2_统计图验证");
        ExcelChartThemeStyler.StyleWorksheetCanvas(ws);
        var sheetName = Convert.ToString(ws.Name) ?? "PoC2_统计图验证";

        // 1. Histogram sample data (A1:A11)
        var histData = new double[] { 10, 12, 13, 14, 15, 15, 16, 17, 18, 20 };
        var histCol = new object[histData.Length + 1, 1];
        histCol[0, 0] = "样本实测值";
        for (var i = 0; i < histData.Length; i++) histCol[i + 1, 0] = histData[i];
        ws.Range["A1:A11"].Value2 = histCol;
        ws.Range["A1"].Interior.Color = ExcelAuxAreaWriter.Rgb(0xF6, 0xF8, 0xFA);
        ws.Range["A1"].Font.Bold = true;

        var srcRef = SheetNameEscaper.BuildRangeRef(sheetName, "$A$2:$A$11");
        var histRes = HistogramCalculator.Calculate(histData, new HistogramOptions { SourceRangeRef = srcRef });
        if (!histRes.Success) throw new InvalidOperationException(histRes.ErrorMessage);

        var hPlan = histRes.Value!;
        var hMatrix = new object[hPlan.Bins.Count + 1, 2];
        hMatrix[0, 0] = "分箱区间";
        hMatrix[0, 1] = "频数(COUNTIFS)";
        for (var i = 0; i < hPlan.Bins.Count; i++)
        {
            hMatrix[i + 1, 0] = hPlan.Bins[i].Label;
            hMatrix[i + 1, 1] = hPlan.Bins[i].Count;
        }

        var histAux = ExcelAuxAreaWriter.AllocateAndWrite(ws, 1, 4, hMatrix, "histogram", "实时公式", "IC_POC2_HIST");
        // Single batched 2D Formula write for COUNTIFS column
        var formulaCol = new object[hPlan.Bins.Count, 1];
        for (var i = 0; i < hPlan.Bins.Count; i++) formulaCol[i, 0] = hPlan.Bins[i].CountIfsFormula;
        ws.Range[ws.Cells[histAux.StartRow + 1, histAux.StartCol + 1], ws.Cells[histAux.StartRow + hPlan.Bins.Count, histAux.StartCol + 1]].Formula = formulaCol;

        dynamic histObj = ws.ChartObjects().Add(470, 16, ExcelChartThemeStyler.DefaultWidthPt, ExcelChartThemeStyler.DefaultHeightPt);
        dynamic histChart = histObj.Chart;
        histChart.ChartType = XlColumnClustered;
        histChart.SetSourceData(
            ws.Range[ws.Cells[histAux.StartRow, histAux.StartCol], ws.Cells[histAux.StartRow + hPlan.Bins.Count, histAux.StartCol + 1]],
            XlColumns);
        histChart.ChartGroups(1).GapWidth = 0;

        ExcelChartThemeStyler.ApplyBaseStyle(histChart, "PoC-2 直方图（COUNTIFS 实时分箱）", 13.5f, showLegend: false);
        ExcelChartThemeStyler.StyleAxis(histChart, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true, axisTitle: "分箱区间");
        ExcelChartThemeStyler.StyleAxis(histChart, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, axisTitle: "频数", numberFormat: "0");
        try { histChart.Axes(XlValue).MinimumScale = 0; } catch { /* ignore */ }

        dynamic sHist = histChart.SeriesCollection(1);
        sHist.Format.Fill.ForeColor.RGB = ExcelChartThemeStyler.InkBlueOrangeSeries[0];
        sHist.Format.Line.Visible = 1;
        sHist.Format.Line.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
        sHist.Format.Line.Weight = 1.0f;
        ExcelChartThemeStyler.StyleDataLabels(sHist, numberFormat: "0", position: XlLabelPositionOutsideEnd);

        ExcelAuxAreaWriter.AttachMetadata(histObj, "IC_POC2_HIST", "Chart", "histogram", sheetName, "A1:A11", histAux, "liveFormula", histRes.SeriesRoles);

        // 2. Boxplot sample data (2 groups, with outlier 40 in Group A)
        var boxGroups = new[]
        {
            new BoxplotGroupInput { Name = "方案A", Values = new double[] { 10, 12, 13, 14, 15, 16, 17, 18, 40 } },
            new BoxplotGroupInput { Name = "方案B", Values = new double[] { 12, 14, 16, 17, 19, 21, 22, 24 } }
        };
        var boxRes = BoxplotCalculator.Calculate(boxGroups, new BoxplotOptions { QuartileMode = QuartileMode.Inclusive });
        if (!boxRes.Success) throw new InvalidOperationException(boxRes.ErrorMessage);

        var bPlan = boxRes.Value!;
        var bMatrix = new object[bPlan.Groups.Count + 1, 7];
        bMatrix[0, 0] = "分组";
        bMatrix[0, 1] = "底座(Q1)";
        bMatrix[0, 2] = "下箱体";
        bMatrix[0, 3] = "上箱体";
        bMatrix[0, 4] = "下须误差";
        bMatrix[0, 5] = "上须误差";
        bMatrix[0, 6] = "均值";
        for (var i = 0; i < bPlan.Groups.Count; i++)
        {
            var g = bPlan.Groups[i];
            bMatrix[i + 1, 0] = g.Name;
            bMatrix[i + 1, 1] = g.BaseSpacer;
            bMatrix[i + 1, 2] = g.LowerBoxHeight;
            bMatrix[i + 1, 3] = g.UpperBoxHeight;
            bMatrix[i + 1, 4] = g.LowerWhiskerError;
            bMatrix[i + 1, 5] = g.UpperWhiskerError;
            bMatrix[i + 1, 6] = g.Mean - bPlan.BaselineOffset;
        }

        var boxAux = ExcelAuxAreaWriter.AllocateAndWrite(ws, 14, 1, bMatrix, "boxplot", "静态快照", "IC_POC2_BOX");
        try
        {
            ws.Range[ws.Cells[boxAux.StartRow + 1, boxAux.StartCol + 1], ws.Cells[boxAux.StartRow + bPlan.Groups.Count, boxAux.StartCol + 6]].NumberFormat = "0.00";
        }
        catch { /* ignore */ }

        dynamic boxObj = ws.ChartObjects().Add(470, 318, ExcelChartThemeStyler.DefaultWidthPt, ExcelChartThemeStyler.DefaultHeightPt);
        dynamic boxChart = boxObj.Chart;
        boxChart.ChartType = XlColumnStacked;
        boxChart.SetSourceData(
            ws.Range[ws.Cells[boxAux.StartRow, boxAux.StartCol], ws.Cells[boxAux.StartRow + bPlan.Groups.Count, boxAux.StartCol + 3]],
            XlColumns);
        boxChart.ChartGroups(1).GapWidth = 110;

        ExcelChartThemeStyler.ApplyBaseStyle(boxChart, "PoC-2 箱形图（QUARTILE.INC · 含均值与离群点）", 13.5f, showLegend: false);
        ExcelChartThemeStyler.StyleAxis(boxChart, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(boxChart, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, axisTitle: "观测值");

        // Series 1: transparent spacer with downward whisker error bar
        dynamic sBase = boxChart.SeriesCollection(1);
        sBase.Format.Fill.Visible = 0;
        sBase.Format.Line.Visible = 0;
        dynamic lowErrRange = ws.Range[ws.Cells[boxAux.StartRow + 1, boxAux.StartCol + 4], ws.Cells[boxAux.StartRow + bPlan.Groups.Count, boxAux.StartCol + 4]];
        sBase.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludeMinus, XlErrorBarTypeCustom, 0, lowErrRange);
        try
        {
            sBase.ErrorBars.EndStyle = 1; // xlCap
            sBase.ErrorBars.Format.Line.ForeColor.RGB = ExcelChartThemeStyler.TitleColor;
            sBase.ErrorBars.Format.Line.Weight = 1.25f;
        }
        catch { /* ignore */ }

        // Series 2 & 3: lower & upper box halves (clear median seam between them)
        dynamic sLow = boxChart.SeriesCollection(2);
        sLow.Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x9E, 0xCA, 0xE1);
        sLow.Format.Line.Visible = 1;
        sLow.Format.Line.ForeColor.RGB = ExcelChartThemeStyler.InkBlueOrangeSeries[0];
        sLow.Format.Line.Weight = 1.25f;

        dynamic sHigh = boxChart.SeriesCollection(3);
        sHigh.Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x6B, 0xAE, 0xD6);
        sHigh.Format.Line.Visible = 1;
        sHigh.Format.Line.ForeColor.RGB = ExcelChartThemeStyler.InkBlueOrangeSeries[0];
        sHigh.Format.Line.Weight = 1.25f;
        dynamic highErrRange = ws.Range[ws.Cells[boxAux.StartRow + 1, boxAux.StartCol + 5], ws.Cells[boxAux.StartRow + bPlan.Groups.Count, boxAux.StartCol + 5]];
        sHigh.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludePlus, XlErrorBarTypeCustom, highErrRange, 0);
        try
        {
            sHigh.ErrorBars.EndStyle = 1;
            sHigh.ErrorBars.Format.Line.ForeColor.RGB = ExcelChartThemeStyler.TitleColor;
            sHigh.ErrorBars.Format.Line.Weight = 1.25f;
        }
        catch { /* ignore */ }

        // Series 4: mean scatter overlay (crisp white-filled dark diamond)
        dynamic sMean = boxChart.SeriesCollection().NewSeries();
        sMean.ChartType = XlXYScatter;
        sMean.Name = "均值";
        sMean.XValues = new object[] { 1.0, 2.0 };
        sMean.Values = ws.Range[ws.Cells[boxAux.StartRow + 1, boxAux.StartCol + 6], ws.Cells[boxAux.StartRow + bPlan.Groups.Count, boxAux.StartCol + 6]];
        try
        {
            sMean.MarkerStyle = XlMarkerStyleDiamond;
            sMean.MarkerSize = 7;
            sMean.MarkerForegroundColor = ExcelChartThemeStyler.TitleColor;
            sMean.MarkerBackgroundColor = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
        }
        catch { /* ignore */ }

        // Series 5: outliers scatter (alert red circle)
        var outX = new List<object>();
        var outY = new List<object>();
        for (var i = 0; i < bPlan.Groups.Count; i++)
        {
            foreach (var ov in bPlan.Groups[i].Outliers)
            {
                outX.Add((double)(i + 1));
                outY.Add(ov - bPlan.BaselineOffset);
            }
        }
        if (outX.Count > 0)
        {
            dynamic sOut = boxChart.SeriesCollection().NewSeries();
            sOut.ChartType = XlXYScatter;
            sOut.Name = "离群点";
            sOut.XValues = outX.ToArray();
            sOut.Values = outY.ToArray();
            try
            {
                sOut.MarkerStyle = XlMarkerStyleCircle;
                sOut.MarkerSize = 7;
                sOut.MarkerForegroundColor = ExcelChartThemeStyler.AlertColor;
                sOut.MarkerBackgroundColor = ExcelChartThemeStyler.AlertColor;
            }
            catch { /* ignore */ }
        }

        ExcelAuxAreaWriter.AttachMetadata(boxObj, "IC_POC2_BOX", "Chart", "boxplot", sheetName, boxAux.Address, boxAux, "staticSnapshot", boxRes.SeriesRoles);

        // Tidy column widths & activate sheet for seamless UX
        try
        {
            ws.Columns["A:G"].ColumnWidth = 11.5;
            ws.Columns["D"].ColumnWidth = 17;
            ws.Activate();
        }
        catch { /* ignore */ }

        return $"PoC-2 已在工作表「{sheetName}」生成出版级样板：直方图（{hPlan.Bins.Count} 箱，COUNTIFS）+ 箱形图（{bPlan.Groups.Count} 组，QUARTILE.INC，离群点 {outX.Count} 个）。";
    }
}
