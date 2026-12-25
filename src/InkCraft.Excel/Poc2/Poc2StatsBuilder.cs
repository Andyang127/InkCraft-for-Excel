using System;
using System.Collections.Generic;
using InkCraft.Core.Charts;
using InkCraft.Core.Formula;

namespace InkCraft.Excel.Poc2;

public static class Poc2StatsBuilder
{
    private const int XlColumnClustered = 51;
    private const int XlColumnStacked = 52;
    private const int XlXYScatter = -4169;
    private const int XlErrorBarDirectionY = 1;
    private const int XlErrorBarIncludePlus = 2;
    private const int XlErrorBarIncludeMinus = 3;
    private const int XlErrorBarTypeCustom = -4114;
    private const int XlColumns = 2;

    public static string BuildPoc2DemoSheet(dynamic wb)
    {
        dynamic ws = ExcelAuxAreaWriter.RecreateDemoSheet(wb, "PoC2_统计图验证");
        var sheetName = Convert.ToString(ws.Name) ?? "PoC2_统计图验证";

        // 1. Histogram sample data (A1:A11)
        var histData = new double[] { 10, 12, 13, 14, 15, 15, 16, 17, 18, 20 };
        var histCol = new object[histData.Length + 1, 1];
        histCol[0, 0] = "样本实测值";
        for (var i = 0; i < histData.Length; i++) histCol[i + 1, 0] = histData[i];
        ws.Range["A1:A11"].Value2 = histCol;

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
            hMatrix[i + 1, 1] = hPlan.Bins[i].CountIfsFormula;
        }

        var histAux = ExcelAuxAreaWriter.AllocateAndWrite(ws, 1, 4, hMatrix, "histogram", "实时公式", "IC_POC2_HIST");
        // Re-apply Formula explicitly on count column to guarantee Excel parses COUNTIFS
        for (var i = 0; i < hPlan.Bins.Count; i++)
        {
            ws.Cells[histAux.StartRow + 1 + i, histAux.StartCol + 1].Formula = hPlan.Bins[i].CountIfsFormula;
        }

        dynamic histObj = ws.ChartObjects().Add(360, 20, 440, 260);
        dynamic histChart = histObj.Chart;
        histChart.ChartType = XlColumnClustered;
        histChart.SetSourceData(
            ws.Range[ws.Cells[histAux.StartRow, histAux.StartCol], ws.Cells[histAux.StartRow + hPlan.Bins.Count, histAux.StartCol + 1]],
            XlColumns);
        histChart.ChartGroups(1).GapWidth = 0;
        histChart.HasTitle = true;
        histChart.ChartTitle.Text = "PoC-2 直方图（COUNTIFS + 零间距传统柱形）";
        histChart.HasLegend = false;
        histChart.SeriesCollection(1).Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x1F, 0x77, 0xB4);
        histChart.SeriesCollection(1).Format.Line.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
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
        bMatrix[0, 1] = "透明底座(Q1)";
        bMatrix[0, 2] = "下箱体(Med-Q1)";
        bMatrix[0, 3] = "上箱体(Q3-Med)";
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
            bMatrix[i + 1, 6] = g.Mean;
        }

        var boxAux = ExcelAuxAreaWriter.AllocateAndWrite(ws, 14, 1, bMatrix, "boxplot", "静态快照", "IC_POC2_BOX");
        dynamic boxObj = ws.ChartObjects().Add(360, 300, 440, 260);
        dynamic boxChart = boxObj.Chart;
        boxChart.ChartType = XlColumnStacked;
        boxChart.SetSourceData(
            ws.Range[ws.Cells[boxAux.StartRow, boxAux.StartCol], ws.Cells[boxAux.StartRow + bPlan.Groups.Count, boxAux.StartCol + 3]],
            XlColumns);
        boxChart.HasTitle = true;
        boxChart.ChartTitle.Text = "PoC-2 箱形图（QUARTILE.INC 辅助区组合图）";
        boxChart.HasLegend = false;

        // Series 1: transparent spacer with downward whisker error bar
        dynamic sBase = boxChart.SeriesCollection(1);
        sBase.Format.Fill.Visible = 0;
        sBase.Format.Line.Visible = 0;
        dynamic lowErrRange = ws.Range[ws.Cells[boxAux.StartRow + 1, boxAux.StartCol + 4], ws.Cells[boxAux.StartRow + bPlan.Groups.Count, boxAux.StartCol + 4]];
        sBase.HasErrorBars = true;
        sBase.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludeMinus, XlErrorBarTypeCustom, 0, lowErrRange);

        // Series 2 & 3: lower & upper box halves
        dynamic sLow = boxChart.SeriesCollection(2);
        sLow.Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x9E, 0xCA, 0xE1);
        sLow.Format.Line.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x1F, 0x77, 0xB4);

        dynamic sHigh = boxChart.SeriesCollection(3);
        sHigh.Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x6B, 0xAE, 0xD6);
        sHigh.Format.Line.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x1F, 0x77, 0xB4);
        dynamic highErrRange = ws.Range[ws.Cells[boxAux.StartRow + 1, boxAux.StartCol + 5], ws.Cells[boxAux.StartRow + bPlan.Groups.Count, boxAux.StartCol + 5]];
        sHigh.HasErrorBars = true;
        sHigh.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludePlus, XlErrorBarTypeCustom, highErrRange, 0);

        // Series 4: mean scatter overlay
        dynamic sMean = boxChart.SeriesCollection().NewSeries();
        sMean.ChartType = XlXYScatter;
        sMean.Name = "均值";
        sMean.XValues = new object[] { 1.0, 2.0 };
        sMean.Values = ws.Range[ws.Cells[boxAux.StartRow + 1, boxAux.StartCol + 6], ws.Cells[boxAux.StartRow + bPlan.Groups.Count, boxAux.StartCol + 6]];

        // Series 5: outliers scatter (if any)
        var outX = new List<object>();
        var outY = new List<object>();
        for (var i = 0; i < bPlan.Groups.Count; i++)
        {
            foreach (var ov in bPlan.Groups[i].Outliers)
            {
                outX.Add((double)(i + 1));
                outY.Add(ov);
            }
        }
        if (outX.Count > 0)
        {
            dynamic sOut = boxChart.SeriesCollection().NewSeries();
            sOut.ChartType = XlXYScatter;
            sOut.Name = "离群点";
            sOut.XValues = outX.ToArray();
            sOut.Values = outY.ToArray();
            sOut.MarkerForegroundColor = ExcelAuxAreaWriter.Rgb(0xD6, 0x27, 0x28);
            sOut.MarkerBackgroundColor = ExcelAuxAreaWriter.Rgb(0xD6, 0x27, 0x28);
        }

        ExcelAuxAreaWriter.AttachMetadata(boxObj, "IC_POC2_BOX", "Chart", "boxplot", sheetName, boxAux.Address, boxAux, "staticSnapshot", boxRes.SeriesRoles);

        return $"PoC-2 已在工作表「{sheetName}」生成：直方图（{hPlan.Bins.Count} 箱，COUNTIFS）+ 箱形图（{bPlan.Groups.Count} 组，QUARTILE.INC，离群点 {outX.Count} 个）。";
    }
}
