using System;
using System.Collections.Generic;
using InkCraft.Core.Metadata;

namespace InkCraft.Excel.Poc2;

public static class Poc3PrimitivesBuilder
{
    private const int XlBarClustered = 57;
    private const int XlXYScatter = -4169;
    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlTickLabelPositionNextToAxis = 4;
    private const int XlErrorBarDirectionX = -4168;
    private const int XlErrorBarIncludeBoth = 1;
    private const int XlErrorBarTypeCustom = -4114;
    private const int XlColumns = 2;

    public static string BuildPoc3DemoSheet(dynamic wb)
    {
        dynamic ws = ExcelAuxAreaWriter.RecreateDemoSheet(wb, "PoC3_原语与格式验证");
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

        dynamic dumbObj = ws.ChartObjects().Add(480, 20, 440, 250);
        dynamic dumbChart = dumbObj.Chart;
        dumbChart.ChartType = XlXYScatter;
        dumbChart.HasTitle = true;
        dumbChart.ChartTitle.Text = "PoC-3 哑铃图（区域误差线 + 单元格值标签 + K 单位）";

        // Series 1: Pre values with custom horizontal error bar connecting to Post (do NOT toggle HasErrorBars=true first, which adds a bogus Y fixedVal=1 error bar!)
        dynamic sPre = dumbChart.SeriesCollection().NewSeries();
        sPre.Name = "前期值";
        sPre.XValues = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 2], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 2]];
        sPre.Values = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 1], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 1]];
        dynamic plusRng = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 4], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 4]];
        dynamic minusRng = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 5], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 5]];
        sPre.ErrorBar(XlErrorBarDirectionX, XlErrorBarIncludeBoth, XlErrorBarTypeCustom, plusRng, minusRng);

        // Series 2: Post values
        dynamic sPost = dumbChart.SeriesCollection().NewSeries();
        sPost.Name = "后期值";
        sPost.XValues = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 3], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 3]];
        sPost.Values = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 1], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 1]];

        // Series 3: labelHelper (Value from Cells on X=0)
        dynamic sLabel = dumbChart.SeriesCollection().NewSeries();
        sLabel.Name = "分类标签辅助";
        sLabel.XValues = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 6], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 6]];
        sLabel.Values = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol + 1], ws.Cells[aux1.StartRow + 3, aux1.StartCol + 1]];
        sLabel.MarkerStyle = -4142; // xlMarkerStyleNone
        sLabel.HasDataLabels = true;
        dynamic catRange = ws.Range[ws.Cells[aux1.StartRow + 1, aux1.StartCol], ws.Cells[aux1.StartRow + 3, aux1.StartCol]];
        sLabel.DataLabels.Format.TextFrame2.TextRange.InsertChartField(7, catRange.Address(External: true)); // msoChartFieldRange = 7
        sLabel.DataLabels.ShowValue = false;
        sLabel.DataLabels.ShowRange = true;

        // K number format template on X-axis
        dumbChart.Axes(XlCategory).TickLabels.NumberFormat = "0.0,\"K\"";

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
        dynamic barObj = ws.ChartObjects().Add(480, 290, 440, 240);
        dynamic barChart = barObj.Chart;
        barChart.ChartType = XlBarClustered;
        barChart.SetSourceData(
            ws.Range[ws.Cells[aux2.StartRow, aux2.StartCol], ws.Cells[aux2.StartRow + 3, aux2.StartCol + 1]],
            XlColumns);
        barChart.HasTitle = true;
        barChart.ChartTitle.Text = "PoC-3 条形逆序（轴自动置顶 + M 单位格式）";
        barChart.HasLegend = false;

        // Spec §5.1 critical rule: ReversePlotOrder=True + NextToAxis (NEVER High!)
        barChart.Axes(XlCategory).ReversePlotOrder = true;
        barChart.Axes(XlValue).TickLabelPosition = XlTickLabelPositionNextToAxis;
        barChart.Axes(XlValue).TickLabels.NumberFormat = "0.0,,\"M\"";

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

        return $"PoC-3 已在工作表「{sheetName}」生成：区域引用误差线 + 单元格值标签 + K/M 格式 + 条形逆序置顶验证。";
    }
}
