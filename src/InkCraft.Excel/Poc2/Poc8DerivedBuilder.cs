using System;
using System.Collections.Generic;
using InkCraft.Core.Charts;
using InkCraft.Core.Metadata;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Poc2;

public static class Poc8DerivedBuilder
{
    private const int XlDoughnut = -4120;
    private const int XlPie = 5;
    private const int XlBarStacked = 58;
    private const int XlBarClustered = 57;
    private const int XlAreaStacked = 76;
    private const int XlRadarFilled = 82;
    private const int XlLineMarkers = 65;
    private const int XlPrimary = 1;
    private const int XlSecondary = 2;
    private const int XlValue = 2;
    private const int XlCategory = 1;
    private const int XlColumns = 2;
    private const int XlErrorBarDirectionY = 1;
    private const int XlErrorBarIncludeBoth = 1;
    private const int XlErrorBarTypeFixedValue = 1;
    private const int XlTickLabelPositionNone = -4142;
    private const int XlMarkerStyleCircle = 8;

    public static string BuildPoc8DemoSheets(dynamic wb)
    {
        // Clean 2-column visual dashboard on PoC8_高风险衍生图门禁; ALL auxiliary matrices live in _InkCraft_Data (zero overlap!)
        dynamic ws = ExcelAuxAreaWriter.RecreateDemoSheet(wb, "PoC8_高风险衍生图门禁");
        dynamic dataSheet = ExcelAuxAreaWriter.RecreateDemoSheet(wb, "_InkCraft_Data");
        ExcelChartThemeStyler.StyleWorksheetCanvas(ws);
        ExcelChartThemeStyler.StyleWorksheetCanvas(dataSheet);

        var sheetName = Convert.ToString(ws.Name) ?? "PoC8_高风险衍生图门禁";
        try
        {
            ws.Cells[1, 1].Value2 = "墨语 · InkCraft — PoC-8 高风险衍生图出版级门禁画板（辅助数据均位于 _InkCraft_Data 工作表，画布零遮挡）";
            ws.Cells[1, 1].Font.Name = ExcelChartThemeStyler.PrimaryZhFont;
            ws.Cells[1, 1].Font.Size = 12;
            ws.Cells[1, 1].Font.Bold = true;
            ws.Cells[1, 1].Font.Color = ExcelChartThemeStyler.TitleColor;
            ws.Rows[1].RowHeight = 26;
        }
        catch { /* ignore */ }

        var waffleSummary = BuildWaffle(wb, dataSheet);
        BuildGauge(ws, dataSheet, sheetName);
        BuildBullet(ws, dataSheet, sheetName);
        BuildMekko(ws, dataSheet, sheetName);
        BuildRose(ws, dataSheet, sheetName);
        BuildPanelGroup(ws, dataSheet, sheetName);

        try
        {
            ws.Activate();
        }
        catch { /* ignore */ }

        return $"PoC-8 全部 6 项高风险衍生图已按出版级规范生成于「{sheetName}」画板与「_InkCraft_Data」（含 {waffleSummary}，辅助区与图表零遮挡）。";
    }

    private static void BuildGauge(dynamic ws, dynamic dataSheet, string sheetName)
    {
        var res = GaugeCalculator.Calculate(new GaugeInput
        {
            Current = 74,
            Min = 0,
            Max = 100,
            Thresholds = new[] { 60.0, 80.0 },
            PointerWidth = 2.0
        });
        var plan = res.Value!;
        var matrix = new object[5, 3];
        matrix[0, 0] = "表盘段";
        matrix[0, 1] = "圆环表盘";
        matrix[0, 2] = "指针饼图";
        var labels = new[] { "差", "中", "优", "隐藏下半圆" };
        for (var i = 0; i < 4; i++)
        {
            matrix[i + 1, 0] = labels[i];
            matrix[i + 1, 1] = plan.DonutSlices[i];
            matrix[i + 1, 2] = i < 3 ? (object)plan.PointerSlices[i] : "";
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(dataSheet, 1, 13, matrix, "gauge", "静态快照", "IC_POC8_GAUGE");
        dynamic obj = ws.ChartObjects().Add(18, 36, 440, 272);
        dynamic ch = obj.Chart;
        ch.ChartType = XlDoughnut;
        ExcelChartThemeStyler.ApplyBaseStyle(ch, "PoC-8 #1 仪表盘（KPI 达成 74 / 100）", 13.5f, showLegend: false);

        dynamic sDial = ch.SeriesCollection().NewSeries();
        sDial.Name = "表盘";
        sDial.Values = dataSheet.Range[dataSheet.Cells[aux.StartRow + 1, aux.StartCol + 1], dataSheet.Cells[aux.StartRow + 4, aux.StartCol + 1]];
        ch.ChartGroups(1).FirstSliceAngle = 270;
        ch.ChartGroups(1).DoughnutHoleSize = 62;

        var colors = new[]
        {
            ExcelAuxAreaWriter.Rgb(0xD5, 0x5E, 0x00),
            ExcelAuxAreaWriter.Rgb(0xF0, 0xE4, 0x42),
            ExcelAuxAreaWriter.Rgb(0x00, 0x9E, 0x73)
        };
        for (var i = 0; i < 3; i++)
        {
            sDial.Points(i + 1).Format.Fill.ForeColor.RGB = colors[i];
            sDial.Points(i + 1).Format.Line.Visible = 1;
            sDial.Points(i + 1).Format.Line.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
            sDial.Points(i + 1).Format.Line.Weight = 1.5f;
        }
        sDial.Points(4).Format.Fill.Visible = 0;
        sDial.Points(4).Format.Line.Visible = 0;

        dynamic sPtr = ch.SeriesCollection().NewSeries();
        sPtr.Name = "指针";
        sPtr.Values = dataSheet.Range[dataSheet.Cells[aux.StartRow + 1, aux.StartCol + 2], dataSheet.Cells[aux.StartRow + 3, aux.StartCol + 2]];
        sPtr.AxisGroup = XlSecondary;
        sPtr.ChartType = XlPie;
        ch.ChartGroups(2).FirstSliceAngle = 270;
        sPtr.Points(1).Format.Fill.Visible = 0;
        sPtr.Points(1).Format.Line.Visible = 0;
        sPtr.Points(2).Format.Fill.ForeColor.RGB = ExcelChartThemeStyler.TitleColor;
        sPtr.Points(2).Format.Line.Visible = 0;
        sPtr.Points(3).Format.Fill.Visible = 0;
        sPtr.Points(3).Format.Line.Visible = 0;

        // Center KPI readout callout inside the donut arch
        try
        {
            dynamic tb = ch.Shapes.AddTextbox(1, 140, 166, 160, 68); // msoTextOrientationHorizontal = 1
            tb.Fill.Visible = 0;
            tb.Line.Visible = 0;
            tb.TextFrame2.MarginTop = 0;
            tb.TextFrame2.MarginBottom = 0;
            tb.TextFrame2.TextRange.Text = "74%\n当前达成（0~100）";
            tb.TextFrame2.TextRange.ParagraphFormat.Alignment = 2; // msoAlignCenter
            tb.TextFrame2.TextRange.Font.NameFarEast = ExcelChartThemeStyler.PrimaryZhFont;
            tb.TextFrame2.TextRange.Font.Name = ExcelChartThemeStyler.PrimaryZhFont;
            tb.TextFrame2.TextRange.Font.Size = 9;
            tb.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = ExcelChartThemeStyler.SubtitleColor;
            tb.TextFrame2.TextRange.Lines(1).Font.Size = 20;
            tb.TextFrame2.TextRange.Lines(1).Font.Bold = -1;
            tb.TextFrame2.TextRange.Lines(1).Font.Fill.ForeColor.RGB = ExcelChartThemeStyler.TitleColor;
        }
        catch { /* ignore if host restricts chart textbox */ }

        ExcelAuxAreaWriter.AttachMetadata(obj, "IC_POC8_GAUGE", "Chart", "gauge", sheetName, aux.Address, aux, "staticSnapshot", res.SeriesRoles);
    }

    private static void BuildBullet(dynamic ws, dynamic dataSheet, string sheetName)
    {
        var res = BulletCalculator.Calculate(new[]
        {
            new BulletItemInput { Name = "营收达成", Actual = 78, Target = 85, Poor = 60, Medium = 80, Good = 100 },
            new BulletItemInput { Name = "毛利达成", Actual = 92, Target = 88, Poor = 60, Medium = 80, Good = 100 }
        });
        var plan = res.Value!;
        var matrix = new object[plan.Rows.Count + 1, 9];
        matrix[0, 0] = "KPI";
        matrix[0, 1] = "差";
        matrix[0, 2] = "中";
        matrix[0, 3] = "优";
        matrix[0, 4] = "实际值";
        matrix[0, 5] = "目标值";
        matrix[0, 6] = "上限_差";
        matrix[0, 7] = "上限_中";
        matrix[0, 8] = "上限_优";
        var rawKpis = new[]
        {
            (poor: 60.0, medium: 80.0, good: 100.0),
            (poor: 60.0, medium: 80.0, good: 100.0)
        };
        for (var i = 0; i < plan.Rows.Count; i++)
        {
            var r = plan.Rows[i];
            matrix[i + 1, 0] = r.Name;
            matrix[i + 1, 1] = r.Band1Width;
            matrix[i + 1, 2] = r.Band2Width;
            matrix[i + 1, 3] = r.Band3Width;
            matrix[i + 1, 4] = r.Actual;
            matrix[i + 1, 5] = r.Target;
            matrix[i + 1, 6] = rawKpis[i].poor;
            matrix[i + 1, 7] = rawKpis[i].medium;
            matrix[i + 1, 8] = rawKpis[i].good;
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(dataSheet, 1, 18, matrix, "bullet", "实时公式", "IC_POC8_BULLET");
        // Live L2 formulas computing incremental band widths from cumulative thresholds
        var bandFormulas = new object[plan.Rows.Count, 3];
        var colPoor = ColumnIndexToLetter(aux.StartCol + 6);
        var colMed = ColumnIndexToLetter(aux.StartCol + 7);
        var colGood = ColumnIndexToLetter(aux.StartCol + 8);
        for (var i = 0; i < plan.Rows.Count; i++)
        {
            var rr = aux.StartRow + 1 + i;
            bandFormulas[i, 0] = $"={colPoor}{rr}";
            bandFormulas[i, 1] = $"=MAX(0,{colMed}{rr}-{colPoor}{rr})";
            bandFormulas[i, 2] = $"=MAX(0,{colGood}{rr}-{colMed}{rr})";
        }
        dataSheet.Range[dataSheet.Cells[aux.StartRow + 1, aux.StartCol + 1], dataSheet.Cells[aux.StartRow + plan.Rows.Count, aux.StartCol + 3]].Formula = bandFormulas;
        dynamic obj = ws.ChartObjects().Add(476, 36, 440, 272);
        dynamic ch = obj.Chart;
        ch.ChartType = XlBarStacked;
        ch.SetSourceData(
            dataSheet.Range[dataSheet.Cells[aux.StartRow, aux.StartCol], dataSheet.Cells[aux.StartRow + plan.Rows.Count, aux.StartCol + 5]],
            XlColumns);

        ExcelChartThemeStyler.ApplyBaseStyle(ch, "PoC-8 #2 子弹图（灰阶区间 · 深柱实际 · 红标目标）", 13.5f, showLegend: false);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, numberFormat: "0");

        ch.ChartGroups(1).GapWidth = 45;
        ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xBF, 0xBF, 0xBF);
        ch.SeriesCollection(2).Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xD9, 0xD9, 0xD9);
        ch.SeriesCollection(3).Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xEF, 0xEF, 0xEF);
        for (var b = 1; b <= 3; b++) ch.SeriesCollection(b).Format.Line.Visible = 0;

        // Live Excel 2024 COM forbids xlBarStacked + xlXYScatter (0xB0D70194).
        // Use Secondary xlBarClustered (Overlap=100, GapWidth=180) for narrow Actual bar + Target ErrorBar vertical cap.
        dynamic sAct = ch.SeriesCollection(4);
        sAct.AxisGroup = XlSecondary;
        sAct.ChartType = XlBarClustered;
        sAct.Format.Fill.ForeColor.RGB = ExcelChartThemeStyler.TitleColor;
        sAct.Format.Line.Visible = 0;

        dynamic sTgt = ch.SeriesCollection(5);
        sTgt.AxisGroup = XlSecondary;
        sTgt.ChartType = XlBarClustered;
        sTgt.Format.Fill.Visible = 0;
        sTgt.Format.Line.Visible = 0;
        sTgt.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludeBoth, XlErrorBarTypeFixedValue, 0.01, 0.01);
        sTgt.ErrorBars.EndStyle = 1; // xlCap
        sTgt.ErrorBars.Format.Line.ForeColor.RGB = ExcelChartThemeStyler.AlertColor;
        sTgt.ErrorBars.Format.Line.Weight = 3.0f;

        ch.ChartGroups(2).Overlap = 100;
        ch.ChartGroups(2).GapWidth = 180;

        ch.Axes(XlValue, XlPrimary).MinimumScale = 0;
        ch.Axes(XlValue, XlPrimary).MaximumScale = plan.AxisMax;
        ch.Axes(XlValue, XlSecondary).MinimumScale = 0;
        ch.Axes(XlValue, XlSecondary).MaximumScale = plan.AxisMax;
        ch.Axes(XlValue, XlSecondary).TickLabelPosition = XlTickLabelPositionNone;
        try
        {
            ch.Axes(XlValue, XlSecondary).Format.Line.Visible = 0;
            ch.Axes(XlValue, XlSecondary).MajorTickMark = -4142;
            ch.HasAxis[XlCategory, XlSecondary] = false;
        }
        catch { /* ignore */ }

        ExcelAuxAreaWriter.AttachMetadata(obj, "IC_POC8_BULLET", "Chart", "bullet", sheetName, aux.Address, aux, "liveFormula", res.SeriesRoles);
    }

    private static void BuildMekko(dynamic ws, dynamic dataSheet, string sheetName)
    {
        var res = MekkoCalculator.Calculate(new[]
        {
            new MekkoItemInput { Name = "华东", Width = 45, Height = 82 },
            new MekkoItemInput { Name = "华南", Width = 35, Height = 64 },
            new MekkoItemInput { Name = "华北", Width = 20, Height = 91 }
        });
        var plan = res.Value!;
        var cols = plan.Categories.Count + 1;
        var matrix = new object[plan.MatrixRows.Count + 1, cols];
        matrix[0, 0] = "";
        for (var c = 0; c < plan.Categories.Count; c++) matrix[0, c + 1] = plan.Categories[c].Name;
        for (var r = 0; r < plan.MatrixRows.Count; r++)
        {
            matrix[r + 1, 0] = $"{r + 1}%";
            for (var c = 0; c < plan.Categories.Count; c++) matrix[r + 1, c + 1] = plan.MatrixRows[r][c];
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(dataSheet, 1, 26, matrix, "mekko", "静态快照", "IC_POC8_MEKKO");
        dynamic obj = ws.ChartObjects().Add(18, 326, 440, 275);
        dynamic ch = obj.Chart;
        ch.ChartType = XlAreaStacked;
        ch.SetSourceData(
            dataSheet.Range[dataSheet.Cells[aux.StartRow, aux.StartCol], dataSheet.Cells[aux.StartRow + plan.MatrixRows.Count, aux.StartCol + cols - 1]],
            XlColumns);

        ExcelChartThemeStyler.ApplyBaseStyle(ch, "PoC-8 #3 不等宽柱 Mekko（宽=份额% · 高=指标）", 13.5f, showLegend: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, axisTitle: "指标值", numberFormat: "0");
        try
        {
            ch.Axes(XlCategory).TickLabelSpacing = 20;
            ch.Axes(XlCategory).TickMarkSpacing = 20;
            ch.Axes(XlValue).MinimumScale = 0;
        }
        catch { /* ignore */ }

        for (var c = 0; c < plan.Categories.Count; c++)
        {
            dynamic s = ch.SeriesCollection(c + 1);
            s.Format.Fill.ForeColor.RGB = ExcelChartThemeStyler.InkBlueOrangeSeries[c % ExcelChartThemeStyler.InkBlueOrangeSeries.Length];
            s.Format.Line.Visible = 0;
        }

        ExcelAuxAreaWriter.AttachMetadata(obj, "IC_POC8_MEKKO", "Chart", "mekko", sheetName, aux.Address, aux, "staticSnapshot", res.SeriesRoles);
    }

    private static void BuildRose(dynamic ws, dynamic dataSheet, string sheetName)
    {
        var res = RoseCalculator.Calculate(
            new[]
            {
                new RoseItemInput { Name = "Q1", Value = 100 },
                new RoseItemInput { Name = "Q2", Value = 64 },
                new RoseItemInput { Name = "Q3", Value = 144 },
                new RoseItemInput { Name = "Q4", Value = 81 }
            },
            new RoseOptions { Scaling = RoseScalingMode.Area, TotalVertices = 360 });
        var plan = res.Value!;
        var cols = plan.Sectors.Count + 1;
        var matrix = new object[plan.Vertices.Count + 1, cols];
        matrix[0, 0] = "";
        for (var s = 0; s < plan.Sectors.Count; s++) matrix[0, s + 1] = plan.Sectors[s].Name;

        for (var r = 0; r < plan.Vertices.Count; r++)
        {
            var v = plan.Vertices[r];
            matrix[r + 1, 0] = v.Label;
            for (var s = 0; s < plan.Sectors.Count; s++)
            {
                matrix[r + 1, s + 1] = s == v.SectorIndex ? v.Radius : 0.0;
            }
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(dataSheet, 1, 32, matrix, "rose", "静态快照", "IC_POC8_ROSE");
        dynamic obj = ws.ChartObjects().Add(476, 326, 440, 275);
        dynamic ch = obj.Chart;
        ch.ChartType = XlRadarFilled;
        // Explicit NewSeries() binding guarantees all 360 vertices + single-cell <c:tx>
        dynamic labelRange = dataSheet.Range[dataSheet.Cells[aux.StartRow + 1, aux.StartCol], dataSheet.Cells[aux.StartRow + plan.Vertices.Count, aux.StartCol]];
        for (var s = 0; s < plan.Sectors.Count; s++)
        {
            dynamic ser = ch.SeriesCollection().NewSeries();
            ser.Name = dataSheet.Cells[aux.StartRow, aux.StartCol + 1 + s];
            ser.XValues = labelRange;
            ser.Values = dataSheet.Range[dataSheet.Cells[aux.StartRow + 1, aux.StartCol + 1 + s], dataSheet.Cells[aux.StartRow + plan.Vertices.Count, aux.StartCol + 1 + s]];
            ser.Format.Fill.ForeColor.RGB = ExcelChartThemeStyler.InkBlueOrangeSeries[s % ExcelChartThemeStyler.InkBlueOrangeSeries.Length];
            ser.Format.Line.Visible = 0;
        }

        ExcelChartThemeStyler.ApplyBaseStyle(ch, "PoC-8 #4 南丁格尔玫瑰图（360 点面积比例扇面）", 13.5f, showLegend: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
        try
        {
            ch.Axes(XlValue).TickLabelPosition = XlTickLabelPositionNone;
            ch.ChartGroups(1).HasRadarAxisLabels = true;
            ch.ChartGroups(1).RadarAxisLabels.Font.Name = ExcelChartThemeStyler.PrimaryZhFont;
            ch.ChartGroups(1).RadarAxisLabels.Font.Size = 9.5;
            ch.ChartGroups(1).RadarAxisLabels.Font.Bold = true;
            ch.ChartGroups(1).RadarAxisLabels.Font.Color = ExcelChartThemeStyler.TitleColor;
        }
        catch { /* ignore */ }

        ExcelAuxAreaWriter.AttachMetadata(obj, "IC_POC8_ROSE", "Chart", "rose", sheetName, aux.Address, aux, "staticSnapshot", res.SeriesRoles);
    }

    private static void BuildPanelGroup(dynamic ws, dynamic dataSheet, string sheetName)
    {
        var xValues = new double[] { 1, 2, 3, 4 };
        var series = new[]
        {
            new PanelSeriesInput { Name = "华东", Values = new double[] { 10, 20, 30, 40 } },
            new PanelSeriesInput { Name = "华北", Values = new double[] { 5, 15, 25, 35 } },
            new PanelSeriesInput { Name = "华南", Values = new double[] { 12, 22, 18, 50 } },
            new PanelSeriesInput { Name = "西南", Values = new double[] { 8, 9, 11, 14 } }
        };
        var res = PanelLayoutCalculator.Calculate(xValues, series, overrideCols: 2, subplotWidthPt: 214, subplotHeightPt: 158, gapPt: 12);
        var plan = res.Value!;

        var matrix = new object[xValues.Length + 1, series.Length + 1];
        matrix[0, 0] = "季度";
        for (var s = 0; s < series.Length; s++) matrix[0, s + 1] = series[s].Name;
        for (var r = 0; r < xValues.Length; r++)
        {
            matrix[r + 1, 0] = $"Q{r + 1}";
            for (var s = 0; s < series.Length; s++) matrix[r + 1, s + 1] = series[s].Values[r];
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(dataSheet, 1, 39, matrix, "panel", "实时公式", plan.GroupId);

        for (var i = 0; i < plan.Subplots.Count; i++)
        {
            var sp = plan.Subplots[i];
            dynamic obj = ws.ChartObjects().Add(18 + sp.LeftPt, 620 + sp.TopPt, sp.WidthPt, sp.HeightPt);
            dynamic ch = obj.Chart;
            ch.ChartType = XlLineMarkers;
            dynamic s = ch.SeriesCollection().NewSeries();
            s.Name = sp.Name;
            s.XValues = dataSheet.Range[dataSheet.Cells[aux.StartRow + 1, aux.StartCol], dataSheet.Cells[aux.StartRow + xValues.Length, aux.StartCol]];
            s.Values = dataSheet.Range[dataSheet.Cells[aux.StartRow + 1, aux.StartCol + 1 + i], dataSheet.Cells[aux.StartRow + xValues.Length, aux.StartCol + 1 + i]];
            try
            {
                s.Format.Line.ForeColor.RGB = ExcelChartThemeStyler.InkBlueOrangeSeries[0];
                s.Format.Line.Weight = 2.0f;
                s.MarkerStyle = XlMarkerStyleCircle;
                s.MarkerSize = 5;
                s.MarkerForegroundColor = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
                s.MarkerBackgroundColor = ExcelChartThemeStyler.InkBlueOrangeSeries[0];
            }
            catch { /* ignore */ }

            ExcelChartThemeStyler.ApplyBaseStyle(ch, $"PoC-8 #6 面板 · {sp.Name}", 11.0f, showLegend: false);
            ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
            ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, numberFormat: "0");
            ch.Axes(XlValue).MinimumScale = plan.YMin;
            ch.Axes(XlValue).MaximumScale = plan.YMax;

            ExcelAuxAreaWriter.AttachMetadata(
                obj,
                $"{plan.GroupId}_{i + 1}",
                "ChartGroup",
                "panel",
                sheetName,
                aux.Address,
                aux,
                "liveFormula",
                res.SeriesRoles,
                groupId: plan.GroupId);
        }
    }

    private static string BuildWaffle(dynamic wb, dynamic dataSheet)
    {
        // Spec §5.3 #11: Waffle lives cleanly in _InkCraft_Data to prevent distorting user data row heights
        var res = WaffleCalculator.Calculate(0.125); // 12.5% -> strictly 13 highlighted cells
        var plan = res.Value!;
        var matrix = new object[10, 10];
        for (var r = 0; r < 10; r++)
        {
            for (var c = 0; c < 10; c++) matrix[r, c] = plan.Grid[r, c];
        }

        try
        {
            dataSheet.Cells[1, 1].Value2 = $"PoC-8 #5 华夫饼图：达成率 12.5%（高亮 {plan.HighlightCount} / 100 格，左下起填）";
            dataSheet.Cells[1, 1].Font.Name = ExcelChartThemeStyler.PrimaryZhFont;
            dataSheet.Cells[1, 1].Font.Size = 11;
            dataSheet.Cells[1, 1].Font.Bold = true;
            dataSheet.Cells[1, 1].Font.Color = ExcelChartThemeStyler.TitleColor;
            dataSheet.Rows[1].RowHeight = 22;
        }
        catch { /* ignore */ }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(dataSheet, 3, 1, matrix, "waffle", "静态快照", "IC_POC8_WAFFLE", shiftDown: true);
        dynamic gridRange = dataSheet.Range[
            dataSheet.Cells[aux.StartRow, aux.StartCol],
            dataSheet.Cells[aux.StartRow + 9, aux.StartCol + 9]];

        // Square cell sizing + hide numbers via ;;;
        gridRange.RowHeight = 18;
        gridRange.ColumnWidth = 2.6;
        gridRange.NumberFormat = ";;;";
        gridRange.Interior.Color = ExcelAuxAreaWriter.Rgb(0xE9, 0xEC, 0xEF);
        gridRange.Borders.Color = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
        gridRange.Borders.Weight = 2; // xlThin

        // Conditional formatting strictly: CellValue <= k (13)
        gridRange.FormatConditions.Delete();
        dynamic fc = gridRange.FormatConditions.Add(1, 8, plan.HighlightCount); // xlCellValue=1, xlLessEqual=8
        fc.Interior.Color = ExcelChartThemeStyler.InkBlueOrangeSeries[0];

        // Register named range _InkCraft_Range_<id>
        wb.Names.Add(Name: "_InkCraft_Range_IC_POC8_WAFFLE", RefersTo: gridRange);
        return $"华夫饼 12.5% → {plan.HighlightCount} 格于 _InkCraft_Data";
    }

    private static string ColumnIndexToLetter(int colIndex)
    {
        var result = string.Empty;
        var n = colIndex;
        while (n > 0)
        {
            n--;
            result = (char)('A' + (n % 26)) + result;
            n /= 26;
        }
        return result;
    }
}
