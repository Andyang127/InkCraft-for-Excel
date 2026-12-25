using System;
using System.Collections.Generic;
using InkCraft.Core.Charts;
using InkCraft.Core.Metadata;

namespace InkCraft.Excel.Poc2;

public static class Poc8DerivedBuilder
{
    private const int XlDoughnut = -4120;
    private const int XlPie = 5;
    private const int XlBarStacked = 58;
    private const int XlBarClustered = 57;
    private const int XlXYScatter = -4169;
    private const int XlAreaStacked = 76;
    private const int XlRadarFilled = 82;
    private const int XlLine = 4;
    private const int XlPrimary = 1;
    private const int XlSecondary = 2;
    private const int XlValue = 2;
    private const int XlCategory = 1;
    private const int XlColumns = 2;
    private const int XlErrorBarDirectionY = 1;
    private const int XlErrorBarIncludeBoth = 1;
    private const int XlErrorBarTypeFixedValue = 1;

    public static string BuildPoc8DemoSheets(dynamic wb)
    {
        dynamic ws = ExcelAuxAreaWriter.RecreateDemoSheet(wb, "PoC8_高风险衍生图门禁");
        var sheetName = Convert.ToString(ws.Name) ?? "PoC8_高风险衍生图门禁";

        BuildGauge(ws, sheetName);
        BuildBullet(ws, sheetName);
        BuildMekko(ws, sheetName);
        BuildRose(ws, sheetName);
        BuildPanelGroup(ws, sheetName);
        var waffleSummary = BuildWaffle(wb);

        return $"PoC-8 全部 6 项高风险衍生图已在「{sheetName}」与「_InkCraft_Data」生成完成（含 {waffleSummary}）。";
    }

    private static void BuildGauge(dynamic ws, string sheetName)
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

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(ws, 1, 1, matrix, "gauge", "静态快照", "IC_POC8_GAUGE");
        dynamic obj = ws.ChartObjects().Add(20, 140, 360, 220);
        dynamic ch = obj.Chart;
        ch.ChartType = XlDoughnut;
        ch.HasTitle = true;
        ch.ChartTitle.Text = "PoC-8 #1 仪表盘（74 / 100，3 段语义色）";
        ch.HasLegend = false;

        dynamic sDial = ch.SeriesCollection().NewSeries();
        sDial.Name = "表盘";
        sDial.Values = ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol + 1], ws.Cells[aux.StartRow + 4, aux.StartCol + 1]];
        ch.ChartGroups(1).FirstSliceAngle = 270;
        ch.ChartGroups(1).DoughnutHoleSize = 62;

        var colors = new[]
        {
            ExcelAuxAreaWriter.Rgb(0xD5, 0x5E, 0x00),
            ExcelAuxAreaWriter.Rgb(0xF0, 0xE4, 0x42),
            ExcelAuxAreaWriter.Rgb(0x00, 0x9E, 0x73)
        };
        for (var i = 0; i < 3; i++) sDial.Points(i + 1).Format.Fill.ForeColor.RGB = colors[i];
        sDial.Points(4).Format.Fill.Visible = 0;
        sDial.Points(4).Format.Line.Visible = 0;

        dynamic sPtr = ch.SeriesCollection().NewSeries();
        sPtr.Name = "指针";
        sPtr.Values = ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol + 2], ws.Cells[aux.StartRow + 3, aux.StartCol + 2]];
        sPtr.AxisGroup = XlSecondary;
        sPtr.ChartType = XlPie;
        ch.ChartGroups(2).FirstSliceAngle = 270;
        sPtr.Points(1).Format.Fill.Visible = 0;
        sPtr.Points(1).Format.Line.Visible = 0;
        sPtr.Points(2).Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x1F, 0x23, 0x28);
        sPtr.Points(3).Format.Fill.Visible = 0;
        sPtr.Points(3).Format.Line.Visible = 0;

        ExcelAuxAreaWriter.AttachMetadata(obj, "IC_POC8_GAUGE", "Chart", "gauge", sheetName, aux.Address, aux, "staticSnapshot", res.SeriesRoles);
    }

    private static void BuildBullet(dynamic ws, string sheetName)
    {
        var res = BulletCalculator.Calculate(new[]
        {
            new BulletItemInput { Name = "营收达成", Actual = 78, Target = 85, Poor = 60, Medium = 80, Good = 100 },
            new BulletItemInput { Name = "毛利达成", Actual = 92, Target = 88, Poor = 60, Medium = 80, Good = 100 }
        });
        var plan = res.Value!;
        var matrix = new object[plan.Rows.Count + 1, 6];
        matrix[0, 0] = "KPI";
        matrix[0, 1] = "差";
        matrix[0, 2] = "中";
        matrix[0, 3] = "优";
        matrix[0, 4] = "实际值";
        matrix[0, 5] = "目标值";
        for (var i = 0; i < plan.Rows.Count; i++)
        {
            var r = plan.Rows[i];
            matrix[i + 1, 0] = r.Name;
            matrix[i + 1, 1] = r.Band1Width;
            matrix[i + 1, 2] = r.Band2Width;
            matrix[i + 1, 3] = r.Band3Width;
            matrix[i + 1, 4] = r.Actual;
            matrix[i + 1, 5] = r.Target;
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(ws, 1, 6, matrix, "bullet", "实时公式", "IC_POC8_BULLET");
        dynamic obj = ws.ChartObjects().Add(400, 140, 380, 220);
        dynamic ch = obj.Chart;
        ch.ChartType = XlBarStacked;
        ch.SetSourceData(
            ws.Range[ws.Cells[aux.StartRow, aux.StartCol], ws.Cells[aux.StartRow + plan.Rows.Count, aux.StartCol + 5]],
            XlColumns);
        ch.HasTitle = true;
        ch.ChartTitle.Text = "PoC-8 #2 子弹图（累计差分灰阶 + 次轴实际 + 目标点）";
        ch.HasLegend = false;

        ch.ChartGroups(1).GapWidth = 40;
        ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xBF, 0xBF, 0xBF);
        ch.SeriesCollection(2).Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xD9, 0xD9, 0xD9);
        ch.SeriesCollection(3).Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xEF, 0xEF, 0xEF);

        // Live Excel 2024 COM forbids xlBarStacked + xlXYScatter (0xB0D70194).
        // Use Secondary xlBarClustered (Overlap=100, GapWidth=180) for narrow Actual bar + Target ErrorBar vertical cap.
        dynamic sAct = ch.SeriesCollection(4);
        sAct.AxisGroup = XlSecondary;
        sAct.ChartType = XlBarClustered;
        sAct.Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x1F, 0x23, 0x28);
        sAct.Format.Line.Visible = 0;

        dynamic sTgt = ch.SeriesCollection(5);
        sTgt.AxisGroup = XlSecondary;
        sTgt.ChartType = XlBarClustered;
        sTgt.Format.Fill.Visible = 0;
        sTgt.Format.Line.Visible = 0;
        sTgt.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludeBoth, XlErrorBarTypeFixedValue, 0.01, 0.01); // xlY=1, Both=1, FixedValue=1 -> crisp vertical cap tick at Target
        sTgt.ErrorBars.EndStyle = 1; // xlCap
        sTgt.ErrorBars.Format.Line.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0xD6, 0x27, 0x28);
        sTgt.ErrorBars.Format.Line.Weight = 2.5f;

        ch.ChartGroups(2).Overlap = 100;
        ch.ChartGroups(2).GapWidth = 180;

        ch.Axes(XlValue, XlPrimary).MinimumScale = 0;
        ch.Axes(XlValue, XlPrimary).MaximumScale = plan.AxisMax;
        ch.Axes(XlValue, XlSecondary).MinimumScale = 0;
        ch.Axes(XlValue, XlSecondary).MaximumScale = plan.AxisMax;
        ch.Axes(XlValue, XlSecondary).TickLabelPosition = -4142; // xlNone

        ExcelAuxAreaWriter.AttachMetadata(obj, "IC_POC8_BULLET", "Chart", "bullet", sheetName, aux.Address, aux, "liveFormula", res.SeriesRoles);
    }

    private static void BuildMekko(dynamic ws, string sheetName)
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
        matrix[0, 0] = ""; // Blank top-left cell ensures Excel treats col 0 as Category labels, not a data series
        for (var c = 0; c < plan.Categories.Count; c++) matrix[0, c + 1] = plan.Categories[c].Name;
        for (var r = 0; r < plan.MatrixRows.Count; r++)
        {
            matrix[r + 1, 0] = $"{r + 1}%";
            for (var c = 0; c < plan.Categories.Count; c++) matrix[r + 1, c + 1] = plan.MatrixRows[r][c];
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(ws, 1, 14, matrix, "mekko", "静态快照", "IC_POC8_MEKKO");
        dynamic obj = ws.ChartObjects().Add(20, 380, 360, 220);
        dynamic ch = obj.Chart;
        ch.ChartType = XlAreaStacked;
        ch.SetSourceData(
            ws.Range[ws.Cells[aux.StartRow, aux.StartCol], ws.Cells[aux.StartRow + plan.MatrixRows.Count, aux.StartCol + cols - 1]],
            XlColumns);
        ch.HasTitle = true;
        ch.ChartTitle.Text = "PoC-8 #3 不等宽柱 Mekko（100 行最大余数法）";

        ExcelAuxAreaWriter.AttachMetadata(obj, "IC_POC8_MEKKO", "Chart", "mekko", sheetName, aux.Address, aux, "staticSnapshot", res.SeriesRoles);
    }

    private static void BuildRose(dynamic ws, string sheetName)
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
        matrix[0, 0] = ""; // Blank top-left cell ensures Excel treats col 0 as angular category labels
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

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(ws, 1, 20, matrix, "rose", "静态快照", "IC_POC8_ROSE");
        dynamic obj = ws.ChartObjects().Add(400, 380, 380, 240);
        dynamic ch = obj.Chart;
        ch.ChartType = XlRadarFilled;
        // Explicit NewSeries() binding prevents SetSourceData from misinterpreting sparse leading empty labels as multi-row headers
        dynamic labelRange = ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol], ws.Cells[aux.StartRow + plan.Vertices.Count, aux.StartCol]];
        for (var s = 0; s < plan.Sectors.Count; s++)
        {
            dynamic ser = ch.SeriesCollection().NewSeries();
            ser.Name = ws.Cells[aux.StartRow, aux.StartCol + 1 + s];
            ser.XValues = labelRange;
            ser.Values = ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol + 1 + s], ws.Cells[aux.StartRow + plan.Vertices.Count, aux.StartCol + 1 + s]];
        }
        ch.HasTitle = true;
        ch.ChartTitle.Text = "PoC-8 #4 南丁格尔玫瑰图（360 点填充雷达扇面，面积比例）";

        ExcelAuxAreaWriter.AttachMetadata(obj, "IC_POC8_ROSE", "Chart", "rose", sheetName, aux.Address, aux, "staticSnapshot", res.SeriesRoles);
    }

    private static void BuildPanelGroup(dynamic ws, string sheetName)
    {
        var xValues = new double[] { 1, 2, 3, 4 };
        var series = new[]
        {
            new PanelSeriesInput { Name = "华东", Values = new double[] { 10, 20, 30, 40 } },
            new PanelSeriesInput { Name = "华北", Values = new double[] { 5, 15, 25, 35 } },
            new PanelSeriesInput { Name = "华南", Values = new double[] { 12, 22, 18, 50 } },
            new PanelSeriesInput { Name = "西南", Values = new double[] { 8, 9, 11, 14 } }
        };
        var res = PanelLayoutCalculator.Calculate(xValues, series, subplotWidthPt: 185, subplotHeightPt: 130, gapPt: 10);
        var plan = res.Value!;

        var matrix = new object[xValues.Length + 1, series.Length + 1];
        matrix[0, 0] = "季度";
        for (var s = 0; s < series.Length; s++) matrix[0, s + 1] = series[s].Name;
        for (var r = 0; r < xValues.Length; r++)
        {
            matrix[r + 1, 0] = $"Q{r + 1}";
            for (var s = 0; s < series.Length; s++) matrix[r + 1, s + 1] = series[s].Values[r];
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(ws, 1, 27, matrix, "panel", "实时公式", plan.GroupId);

        for (var i = 0; i < plan.Subplots.Count; i++)
        {
            var sp = plan.Subplots[i];
            dynamic obj = ws.ChartObjects().Add(20 + sp.LeftPt, 640 + sp.TopPt, sp.WidthPt, sp.HeightPt);
            dynamic ch = obj.Chart;
            ch.ChartType = XlLine;
            dynamic s = ch.SeriesCollection().NewSeries();
            s.Name = sp.Name;
            s.XValues = ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol], ws.Cells[aux.StartRow + xValues.Length, aux.StartCol]];
            s.Values = ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol + 1 + i], ws.Cells[aux.StartRow + xValues.Length, aux.StartCol + 1 + i]];
            ch.HasTitle = true;
            ch.ChartTitle.Text = $"面板：{sp.Name}";
            ch.HasLegend = false;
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

    private static string BuildWaffle(dynamic wb)
    {
        // Spec §5.3 #11: Waffle defaults to _InkCraft_Data to prevent distorting user data row heights
        dynamic dataSheet = ExcelAuxAreaWriter.GetOrCreateSheet(wb, "_InkCraft_Data");
        var res = WaffleCalculator.Calculate(0.125); // 12.5% -> strictly 13 highlighted cells
        var plan = res.Value!;
        var matrix = new object[10, 10];
        for (var r = 0; r < 10; r++)
        {
            for (var c = 0; c < 10; c++) matrix[r, c] = plan.Grid[r, c];
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(dataSheet, 1, 1, matrix, "waffle", "静态快照", "IC_POC8_WAFFLE", shiftDown: true);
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
        fc.Interior.Color = ExcelAuxAreaWriter.Rgb(0x1F, 0x77, 0xB4);

        // Register named range _InkCraft_Range_<id>
        wb.Names.Add(Name: "_InkCraft_Range_IC_POC8_WAFFLE", RefersTo: gridRange);
        return $"华夫饼 12.5% → {plan.HighlightCount} 格于 _InkCraft_Data";
    }
}
