using System;
using System.Collections.Generic;
using System.Linq;
using InkCraft.Core.Charts;
using InkCraft.Core.Data;
using InkCraft.Core.Host;
using InkCraft.Core.Layout;
using InkCraft.Core.Metadata;
using InkCraft.Core.Styling;
using InkCraft.Excel.Poc2;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Engine;

internal sealed class M1BuiltPayload
{
    public object[,] Matrix { get; set; } = new object[0, 0];
    public List<SeriesRoleEntry> Roles { get; set; } = new();
    public string RefreshMode { get; set; } = "staticSnapshot";
    public object[,]? FormulaCol { get; set; }
    public int FormulaStartColOffset { get; set; } = 1;
    public ParetoPlan? ParetoPlan { get; set; }
    public SpcPlan? SpcPlan { get; set; }
    public GanttPlan? GanttPlan { get; set; }
    public DumbbellPlan? DumbbellPlan { get; set; }
    public TornadoPlan? TornadoPlan { get; set; }
    public QuadrantPlan? QuadrantPlan { get; set; }
    public LollipopPlan? LollipopPlan { get; set; }
    public List<string> Warnings { get; } = new();
}

internal static class ExcelM1ChartBinder
{
    private const int XlColumnClustered = 51;
    private const int XlBarClustered = 57;
    private const int XlBarStacked = 58;
    private const int XlLine = 4;
    private const int XlLineMarkers = 65;
    private const int XlXYScatter = -4169;
    private const int XlXYScatterLinesNoMarkers = 75;
    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlPrimary = 1;
    private const int XlSecondary = 2;
    private const int XlColumns = 2;
    private const int XlTickLabelPositionLow = -4134;
    private const int XlTickLabelPositionNone = -4142;
    private const int XlErrorBarDirectionX = -4168;
    private const int XlErrorBarDirectionY = 1;
    private const int XlErrorBarIncludeBoth = 1;
    private const int XlErrorBarIncludePlus = 2;
    private const int XlErrorBarIncludeMinus = 3;
    private const int XlErrorBarTypeCustom = -4114;
    private const int XlNoCap = 2;
    private const int XlMarkerStyleNone = -4142;
    private const int XlMarkerStyleCircle = 8;
    private const int MsoLineDash = 4;

    public static bool IsM1BinderType(string chartType) => chartType.ToLowerInvariant() switch
    {
        "pareto" or "spc" or "gantt" or "dumbbell" or "tornado" or "quadrant" or "lollipop" => true,
        _ => false
    };

    public static int GetMinCols(string chartType) => chartType.ToLowerInvariant() switch
    {
        "gantt" or "dumbbell" or "tornado" or "quadrant" => 3,
        "spc" => 1,
        _ => 2
    };

    public static int[] GetNumericCols(string chartType, int totalCols) => chartType.ToLowerInvariant() switch
    {
        "gantt" or "dumbbell" or "tornado" or "quadrant" => totalCols >= 3 ? new[] { 1, 2 } : new[] { 1 },
        "spc" => totalCols >= 2 ? new[] { 1 } : new[] { 0 },
        _ => totalCols >= 2 ? new[] { 1 } : new[] { 0 }
    };

    public static M1BuiltPayload BuildPayload(string chartType, SanitizedTableResult sanitized, CreateChartRequest req)
    {
        switch (chartType.ToLowerInvariant())
        {
            case "pareto":
            {
                var items = sanitized.CleanRows.Select(r => new ParetoItemInput
                {
                    Category = Convert.ToString(r[0]) ?? string.Empty,
                    Value = Convert.ToDouble(r[1])
                }).ToList();
                var res = ParetoCalculator.Calculate(items);
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var m = new object[p.Items.Count + 1, 4];
                m[0, 0] = "分类"; m[0, 1] = "数值"; m[0, 2] = "累计占比"; m[0, 3] = "80%基准线";
                for (var i = 0; i < p.Items.Count; i++)
                {
                    m[i + 1, 0] = p.Items[i].Category;
                    m[i + 1, 1] = p.Items[i].Value;
                    m[i + 1, 2] = p.Items[i].CumulativeRatio;
                    m[i + 1, 3] = p.ReferenceThreshold;
                }
                return new M1BuiltPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot", ParetoPlan = p };
            }

            case "spc":
            {
                var hasLabelCol = sanitized.Headers.Count >= 2;
                var pts = sanitized.CleanRows.Select((r, i) => new SpcPointInput
                {
                    Label = hasLabelCol ? (Convert.ToString(r[0]) ?? (i + 1).ToString()) : (i + 1).ToString(),
                    Value = Convert.ToDouble(hasLabelCol ? r[1] : r[0])
                }).ToList();
                var res = SpcCalculator.Calculate(pts, new SpcOptions
                {
                    Mode = string.Equals(req.SpcMode, "ThreeSigma", StringComparison.OrdinalIgnoreCase) ? SpcMode.ThreeSigma : SpcMode.Imr,
                    ClampLclToZero = req.ClampLclToZero,
                    IncludeMrChart = req.IncludeMrChart
                });
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var m = new object?[p.Points.Count + 1, 10];
                m[0, 0] = "序号"; m[0, 1] = "观测值"; m[0, 2] = "UCL"; m[0, 3] = "CL"; m[0, 4] = "LCL"; m[0, 5] = "越界点";
                m[0, 6] = "移动极差MR"; m[0, 7] = "UCL_MR"; m[0, 8] = "CL_MR"; m[0, 9] = "MR越界";
                for (var i = 0; i < p.Points.Count; i++)
                {
                    var pt = p.Points[i];
                    m[i + 1, 0] = pt.Label;
                    m[i + 1, 1] = pt.Value;
                    m[i + 1, 2] = p.Ucl;
                    m[i + 1, 3] = p.Cl;
                    m[i + 1, 4] = p.Lcl;
                    m[i + 1, 5] = pt.IsOutlier ? (object?)pt.Value : null;
                    m[i + 1, 6] = pt.MovingRange.HasValue ? (object?)pt.MovingRange.Value : null;
                    m[i + 1, 7] = p.UclMr;
                    m[i + 1, 8] = p.MrBar;
                    m[i + 1, 9] = pt.IsMrOutlier && pt.MovingRange.HasValue ? (object?)pt.MovingRange.Value : null;
                }
                var payload = new M1BuiltPayload { Matrix = m!, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot", SpcPlan = p };
                foreach (var w in res.Warnings) payload.Warnings.Add(w.Message);
                return payload;
            }

            case "gantt":
            {
                var tasks = sanitized.CleanRows.Select(r => new GanttTaskInput
                {
                    Name = Convert.ToString(r[0]) ?? string.Empty,
                    StartSerial = Convert.ToDouble(r[1]),
                    DurationDays = Convert.ToDouble(r[2])
                }).ToList();
                var res = GanttCalculator.Calculate(tasks);
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var m = new object[p.Tasks.Count + 1, 3];
                m[0, 0] = "任务"; m[0, 1] = "起始占位"; m[0, 2] = "工期(天)";
                for (var i = 0; i < p.Tasks.Count; i++)
                {
                    m[i + 1, 0] = p.Tasks[i].Name;
                    m[i + 1, 1] = p.Tasks[i].StartSerial;
                    m[i + 1, 2] = p.Tasks[i].DurationDays;
                }
                return new M1BuiltPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot", GanttPlan = p };
            }

            case "dumbbell":
            {
                var items = sanitized.CleanRows.Select(r => new DumbbellItemInput
                {
                    Name = Convert.ToString(r[0]) ?? string.Empty,
                    PreValue = Convert.ToDouble(r[1]),
                    PostValue = Convert.ToDouble(r[2])
                }).ToList();
                var res = DumbbellCalculator.Calculate(items);
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var m = new object[p.Items.Count + 1, 7];
                m[0, 0] = "项目"; m[0, 1] = "Y位置"; m[0, 2] = "前期值"; m[0, 3] = "后期值";
                m[0, 4] = "正向差值"; m[0, 5] = "负向差值"; m[0, 6] = "标签X锚点";
                for (var i = 0; i < p.Items.Count; i++)
                {
                    m[i + 1, 0] = p.Items[i].Name;
                    m[i + 1, 1] = p.Items[i].YPosition;
                    m[i + 1, 2] = p.Items[i].PreValue;
                    m[i + 1, 3] = p.Items[i].PostValue;
                    m[i + 1, 4] = p.Items[i].PositiveDelta;
                    m[i + 1, 5] = p.Items[i].NegativeDelta;
                    m[i + 1, 6] = p.LabelAnchorX;
                }
                return new M1BuiltPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "liveFormula", DumbbellPlan = p };
            }

            case "tornado":
            {
                var items = sanitized.CleanRows.Select(r => new TornadoItemInput
                {
                    Category = Convert.ToString(r[0]) ?? string.Empty,
                    LeftValue = Convert.ToDouble(r[1]),
                    RightValue = Convert.ToDouble(r[2])
                }).ToList();
                var res = TornadoCalculator.Calculate(items);
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var m = new object[p.Items.Count + 1, 3];
                m[0, 0] = sanitized.Headers.Count > 0 ? sanitized.Headers[0] : "分类";
                m[0, 1] = sanitized.Headers.Count > 1 ? sanitized.Headers[1] : "左侧";
                m[0, 2] = sanitized.Headers.Count > 2 ? sanitized.Headers[2] : "右侧";
                for (var i = 0; i < p.Items.Count; i++)
                {
                    m[i + 1, 0] = p.Items[i].Category;
                    m[i + 1, 1] = p.Items[i].LeftNegated;
                    m[i + 1, 2] = p.Items[i].RightValue;
                }
                return new M1BuiltPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot", TornadoPlan = p };
            }

            case "quadrant":
            {
                var items = sanitized.CleanRows.Select(r => new QuadrantPointInput
                {
                    Label = Convert.ToString(r[0]) ?? string.Empty,
                    X = Convert.ToDouble(r[1]),
                    Y = Convert.ToDouble(r[2])
                }).ToList();
                var mode = string.Equals(req.QuadrantCrosshairMode, "median", StringComparison.OrdinalIgnoreCase)
                    ? QuadrantCrosshairMode.Median
                    : QuadrantCrosshairMode.Mean;
                var res = QuadrantCalculator.Calculate(items, new QuadrantOptions { CrosshairMode = mode });
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var m = new object[p.Points.Count + 1, 4];
                m[0, 0] = "名称"; m[0, 1] = sanitized.Headers.Count > 1 ? sanitized.Headers[1] : "X";
                m[0, 2] = sanitized.Headers.Count > 2 ? sanitized.Headers[2] : "Y"; m[0, 3] = "象限";
                for (var i = 0; i < p.Points.Count; i++)
                {
                    m[i + 1, 0] = p.Points[i].Label;
                    m[i + 1, 1] = p.Points[i].X;
                    m[i + 1, 2] = p.Points[i].Y;
                    m[i + 1, 3] = $"Q{p.Points[i].Quadrant}";
                }
                return new M1BuiltPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot", QuadrantPlan = p };
            }

            case "lollipop":
            {
                var items = sanitized.CleanRows.Select(r => new LollipopItemInput
                {
                    Category = Convert.ToString(r[0]) ?? string.Empty,
                    Value = Convert.ToDouble(r[1])
                }).ToList();
                var res = LollipopCalculator.Calculate(items);
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var m = new object[p.Items.Count + 1, 6];
                m[0, 0] = "分类"; m[0, 1] = "序号X"; m[0, 2] = "数值"; m[0, 3] = "下杆误差"; m[0, 4] = "上杆误差"; m[0, 5] = "标签Y锚点";
                for (var i = 0; i < p.Items.Count; i++)
                {
                    m[i + 1, 0] = p.Items[i].Category;
                    m[i + 1, 1] = p.Items[i].XIndex;
                    m[i + 1, 2] = p.Items[i].Value;
                    m[i + 1, 3] = p.Items[i].MinusStemError;
                    m[i + 1, 4] = p.Items[i].PlusStemError;
                    m[i + 1, 5] = 0.0;
                }
                return new M1BuiltPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot", LollipopPlan = p };
            }

            default:
                throw new InvalidOperationException($"Unsupported M1 chart type: {chartType}");
        }
    }

    public static void BindChart(dynamic chartObj, string chartType, AuxPlacement aux, M1BuiltPayload payload, string themeId, string title)
    {
        dynamic ch = chartObj.Chart;
        dynamic ws = aux.Sheet;
        var theme = ThemeRegistry.GetTheme(themeId);
        while (Convert.ToInt32(ch.SeriesCollection().Count) > 0) ch.SeriesCollection(1).Delete();

        switch (chartType.ToLowerInvariant())
        {
            case "pareto":
                BindPareto(ch, ws, aux, payload.ParetoPlan!, theme, title);
                break;
            case "spc":
                BindSpcI(ch, ws, aux, payload.SpcPlan!, theme, title);
                break;
            case "gantt":
                BindGantt(ch, ws, aux, payload.GanttPlan!, theme, title);
                break;
            case "dumbbell":
                BindDumbbell(ch, ws, aux, payload.DumbbellPlan!, theme, title);
                break;
            case "tornado":
                BindTornado(ch, ws, aux, payload.TornadoPlan!, theme, title);
                break;
            case "quadrant":
                BindQuadrant(ch, ws, aux, payload.QuadrantPlan!, theme, title);
                break;
            case "lollipop":
                BindLollipop(ch, ws, aux, payload.LollipopPlan!, theme, title);
                break;
        }
    }

    public static void BindSpcMrSubchart(dynamic mrChartObj, AuxPlacement aux, SpcPlan plan, string themeId, string title)
    {
        dynamic ch = mrChartObj.Chart;
        dynamic ws = aux.Sheet;
        var theme = ThemeRegistry.GetTheme(themeId);
        while (Convert.ToInt32(ch.SeriesCollection().Count) > 0) ch.SeriesCollection(1).Delete();

        var r1 = aux.StartRow + 1;
        var r2 = aux.StartRow + plan.Points.Count;
        dynamic xRng = ws.Range[ws.Cells[r1, aux.StartCol], ws.Cells[r2, aux.StartCol]];
        ch.ChartType = XlLineMarkers;

        dynamic sMr = ch.SeriesCollection().NewSeries();
        sMr.Name = "移动极差 MR";
        sMr.XValues = xRng;
        sMr.Values = ws.Range[ws.Cells[r1, aux.StartCol + 6], ws.Cells[r2, aux.StartCol + 6]];
        sMr.Format.Line.ForeColor.RGB = theme.SeriesRgb[0];
        sMr.Format.Line.Weight = 1.75f;

        dynamic sUcl = ch.SeriesCollection().NewSeries();
        sUcl.ChartType = XlLine;
        sUcl.Name = $"UCL_MR ({plan.UclMr:0.##})";
        sUcl.XValues = xRng;
        sUcl.Values = ws.Range[ws.Cells[r1, aux.StartCol + 7], ws.Cells[r2, aux.StartCol + 7]];
        sUcl.Format.Line.ForeColor.RGB = theme.AlertRgb;
        sUcl.Format.Line.DashStyle = MsoLineDash;

        dynamic sCl = ch.SeriesCollection().NewSeries();
        sCl.ChartType = XlLine;
        sCl.Name = $"CL_MR ({plan.MrBar:0.##})";
        sCl.XValues = xRng;
        sCl.Values = ws.Range[ws.Cells[r1, aux.StartCol + 8], ws.Cells[r2, aux.StartCol + 8]];
        sCl.Format.Line.ForeColor.RGB = theme.MutedRgb[0];

        // Important #6: bind column 9 (MR越界) outlier red markers
        dynamic sMrOut = ch.SeriesCollection().NewSeries();
        sMrOut.ChartType = XlLineMarkers;
        sMrOut.Name = "MR越界点";
        sMrOut.XValues = xRng;
        sMrOut.Values = ws.Range[ws.Cells[r1, aux.StartCol + 9], ws.Cells[r2, aux.StartCol + 9]];
        try
        {
            sMrOut.Format.Line.Visible = 0;
            sMrOut.MarkerStyle = XlMarkerStyleCircle;
            sMrOut.MarkerSize = 8;
            sMrOut.MarkerForegroundColor = theme.AlertRgb;
            sMrOut.MarkerBackgroundColor = theme.AlertRgb;
        }
        catch { /* ignore */ }

        ExcelChartThemeStyler.ApplyBaseStyle(ch, $"{title} · MR 移动极差副图", 12.5f, showLegend: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, axisTitle: "MR");
        try { ch.Axes(XlValue, XlPrimary).MinimumScale = 0; } catch { /* ignore */ }
    }

    private static void BindPareto(dynamic ch, dynamic ws, AuxPlacement aux, ParetoPlan plan, ThemeDefinition theme, string title)
    {
        var r1 = aux.StartRow + 1;
        var r2 = aux.StartRow + plan.Items.Count;
        dynamic catRng = ws.Range[ws.Cells[r1, aux.StartCol], ws.Cells[r2, aux.StartCol]];
        ch.ChartType = XlColumnClustered;

        dynamic sBar = ch.SeriesCollection().NewSeries();
        sBar.Name = "频数/金额";
        sBar.XValues = catRng;
        sBar.Values = ws.Range[ws.Cells[r1, aux.StartCol + 1], ws.Cells[r2, aux.StartCol + 1]];
        sBar.Format.Fill.ForeColor.RGB = theme.SeriesRgb[0];
        sBar.Format.Line.Visible = 0;
        ExcelChartThemeStyler.StyleDataLabels(sBar, position: 2);

        dynamic sCum = ch.SeriesCollection().NewSeries();
        sCum.Name = "累计占比";
        sCum.ChartType = XlLineMarkers;
        sCum.AxisGroup = XlSecondary;
        sCum.XValues = catRng;
        sCum.Values = ws.Range[ws.Cells[r1, aux.StartCol + 2], ws.Cells[r2, aux.StartCol + 2]];
        sCum.Format.Line.ForeColor.RGB = theme.AccentRgb.Length > 1 ? theme.AccentRgb[1] : theme.SeriesRgb[1];
        sCum.Format.Line.Weight = 2.0f;

        dynamic sRef = ch.SeriesCollection().NewSeries();
        sRef.Name = "80% 基准线";
        sRef.ChartType = XlLine;
        sRef.AxisGroup = XlSecondary;
        sRef.XValues = catRng;
        sRef.Values = ws.Range[ws.Cells[r1, aux.StartCol + 3], ws.Cells[r2, aux.StartCol + 3]];
        sRef.Format.Line.ForeColor.RGB = theme.AlertRgb;
        sRef.Format.Line.Weight = 1.25f;
        sRef.Format.Line.DashStyle = MsoLineDash;

        try { ch.ChartGroups(1).GapWidth = 45; } catch { /* ignore */ }
        ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlSecondary, showMajorGridlines: false, showAxisLine: false, numberFormat: "0%");
        try
        {
            ch.Axes(XlValue, XlPrimary).MinimumScale = 0;
            ch.Axes(XlValue, XlSecondary).MinimumScale = 0;
            ch.Axes(XlValue, XlSecondary).MaximumScale = 1.0;
        }
        catch { /* ignore */ }
    }

    private static void BindSpcI(dynamic ch, dynamic ws, AuxPlacement aux, SpcPlan plan, ThemeDefinition theme, string title)
    {
        var r1 = aux.StartRow + 1;
        var r2 = aux.StartRow + plan.Points.Count;
        dynamic xRng = ws.Range[ws.Cells[r1, aux.StartCol], ws.Cells[r2, aux.StartCol]];
        ch.ChartType = XlLineMarkers;

        dynamic sVal = ch.SeriesCollection().NewSeries();
        sVal.Name = "实测值";
        sVal.XValues = xRng;
        sVal.Values = ws.Range[ws.Cells[r1, aux.StartCol + 1], ws.Cells[r2, aux.StartCol + 1]];
        sVal.Format.Line.ForeColor.RGB = theme.SeriesRgb[0];
        sVal.Format.Line.Weight = 1.75f;

        dynamic sUcl = ch.SeriesCollection().NewSeries();
        sUcl.ChartType = XlLine;
        sUcl.Name = $"UCL ({plan.Ucl:0.##})";
        sUcl.XValues = xRng;
        sUcl.Values = ws.Range[ws.Cells[r1, aux.StartCol + 2], ws.Cells[r2, aux.StartCol + 2]];
        sUcl.Format.Line.ForeColor.RGB = theme.AlertRgb;
        sUcl.Format.Line.DashStyle = MsoLineDash;

        dynamic sCl = ch.SeriesCollection().NewSeries();
        sCl.ChartType = XlLine;
        sCl.Name = $"CL ({plan.Cl:0.##})";
        sCl.XValues = xRng;
        sCl.Values = ws.Range[ws.Cells[r1, aux.StartCol + 3], ws.Cells[r2, aux.StartCol + 3]];
        sCl.Format.Line.ForeColor.RGB = theme.MutedRgb[0];

        dynamic sLcl = ch.SeriesCollection().NewSeries();
        sLcl.ChartType = XlLine;
        sLcl.Name = $"LCL ({plan.Lcl:0.##})";
        sLcl.XValues = xRng;
        sLcl.Values = ws.Range[ws.Cells[r1, aux.StartCol + 4], ws.Cells[r2, aux.StartCol + 4]];
        sLcl.Format.Line.ForeColor.RGB = theme.AlertRgb;
        sLcl.Format.Line.DashStyle = MsoLineDash;

        dynamic sOut = ch.SeriesCollection().NewSeries();
        sOut.ChartType = XlLineMarkers;
        sOut.Name = "越界告警点";
        sOut.XValues = xRng;
        sOut.Values = ws.Range[ws.Cells[r1, aux.StartCol + 5], ws.Cells[r2, aux.StartCol + 5]];
        try
        {
            sOut.Format.Line.Visible = 0;
            sOut.MarkerStyle = XlMarkerStyleCircle;
            sOut.MarkerSize = 8;
            sOut.MarkerForegroundColor = theme.AlertRgb;
            sOut.MarkerBackgroundColor = theme.AlertRgb;
        }
        catch { /* ignore */ }

        ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
    }

    private static void BindGantt(dynamic ch, dynamic ws, AuxPlacement aux, GanttPlan plan, ThemeDefinition theme, string title)
    {
        var r1 = aux.StartRow + 1;
        var r2 = aux.StartRow + plan.Tasks.Count;
        dynamic catRng = ws.Range[ws.Cells[r1, aux.StartCol], ws.Cells[r2, aux.StartCol]];
        ch.ChartType = XlBarStacked;

        dynamic sSpacer = ch.SeriesCollection().NewSeries();
        sSpacer.Name = "起始占位";
        sSpacer.XValues = catRng;
        sSpacer.Values = ws.Range[ws.Cells[r1, aux.StartCol + 1], ws.Cells[r2, aux.StartCol + 1]];
        sSpacer.Format.Fill.Visible = 0;
        sSpacer.Format.Line.Visible = 0;

        dynamic sDur = ch.SeriesCollection().NewSeries();
        sDur.Name = "持续工期";
        sDur.XValues = catRng;
        sDur.Values = ws.Range[ws.Cells[r1, aux.StartCol + 2], ws.Cells[r2, aux.StartCol + 2]];
        sDur.Format.Fill.ForeColor.RGB = theme.SeriesRgb[0];
        sDur.Format.Line.Visible = 0;
        ExcelChartThemeStyler.StyleDataLabels(sDur, numberFormat: "0\"天\"");

        try { ch.ChartGroups(1).GapWidth = 65; } catch { /* ignore */ }
        ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: false);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, numberFormat: "m/d");
        try
        {
            ch.Axes(XlCategory, XlPrimary).ReversePlotOrder = true;
            ch.Axes(XlValue, XlPrimary).MinimumScale = plan.MinStartSerial;
            ch.Axes(XlValue, XlPrimary).MaximumScale = plan.MaxEndSerial;
        }
        catch { /* ignore */ }
    }

    private static void BindDumbbell(dynamic ch, dynamic ws, AuxPlacement aux, DumbbellPlan plan, ThemeDefinition theme, string title)
    {
        var r1 = aux.StartRow + 1;
        var r2 = aux.StartRow + plan.Items.Count;
        // Inject Excel-2016 safe live formulas for PosDelta & NegDelta
        var posCol = ColToLetter(aux.StartCol + 2);
        var postCol = ColToLetter(aux.StartCol + 3);
        var fPos = new object[plan.Items.Count, 1];
        var fNeg = new object[plan.Items.Count, 1];
        for (var i = 0; i < plan.Items.Count; i++)
        {
            var row = r1 + i;
            fPos[i, 0] = $"=MAX(0,{postCol}{row}-{posCol}{row})";
            fNeg[i, 0] = $"=MAX(0,{posCol}{row}-{postCol}{row})";
        }
        try
        {
            ws.Range[ws.Cells[r1, aux.StartCol + 4], ws.Cells[r2, aux.StartCol + 4]].Formula = fPos;
            ws.Range[ws.Cells[r1, aux.StartCol + 5], ws.Cells[r2, aux.StartCol + 5]].Formula = fNeg;
        }
        catch { /* ignore */ }

        ch.ChartType = XlXYScatter;
        dynamic yRng = ws.Range[ws.Cells[r1, aux.StartCol + 1], ws.Cells[r2, aux.StartCol + 1]];

        dynamic sPre = ch.SeriesCollection().NewSeries();
        sPre.Name = "前期值";
        sPre.XValues = ws.Range[ws.Cells[r1, aux.StartCol + 2], ws.Cells[r2, aux.StartCol + 2]];
        sPre.Values = yRng;
        try
        {
            sPre.MarkerStyle = XlMarkerStyleCircle;
            sPre.MarkerSize = 8;
            sPre.MarkerForegroundColor = theme.SeriesRgb[0];
            sPre.MarkerBackgroundColor = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
            // X-only error bar WITHOUT pre-toggling HasErrorBars
            sPre.ErrorBar(XlErrorBarDirectionX, XlErrorBarIncludeBoth, XlErrorBarTypeCustom,
                ws.Range[ws.Cells[r1, aux.StartCol + 4], ws.Cells[r2, aux.StartCol + 4]],
                ws.Range[ws.Cells[r1, aux.StartCol + 5], ws.Cells[r2, aux.StartCol + 5]]);
            sPre.ErrorBars.EndStyle = XlNoCap;
            sPre.ErrorBars.Format.Line.ForeColor.RGB = theme.MutedRgb[0];
            sPre.ErrorBars.Format.Line.Weight = 2.0f;
        }
        catch { /* ignore */ }

        dynamic sPost = ch.SeriesCollection().NewSeries();
        sPost.Name = "后期值";
        sPost.XValues = ws.Range[ws.Cells[r1, aux.StartCol + 3], ws.Cells[r2, aux.StartCol + 3]];
        sPost.Values = yRng;
        try
        {
            sPost.MarkerStyle = XlMarkerStyleCircle;
            sPost.MarkerSize = 8;
            var accent = theme.AccentRgb.Length > 1 ? theme.AccentRgb[1] : theme.SeriesRgb[1];
            sPost.MarkerForegroundColor = accent;
            sPost.MarkerBackgroundColor = accent;
        }
        catch { /* ignore */ }

        dynamic sLbl = ch.SeriesCollection().NewSeries();
        sLbl.Name = "标签辅助";
        sLbl.XValues = ws.Range[ws.Cells[r1, aux.StartCol + 6], ws.Cells[r2, aux.StartCol + 6]];
        sLbl.Values = yRng;
        try
        {
            sLbl.MarkerStyle = XlMarkerStyleNone;
            sLbl.HasDataLabels = true;
            sLbl.DataLabels.ShowValue = false;
            sLbl.DataLabels.ShowRange = true;
            sLbl.DataLabels.Format.TextFrame2.TextRange.InsertChartField(7,
                ws.Range[ws.Cells[r1, aux.StartCol], ws.Cells[r2, aux.StartCol]].Address(true, true, 1, true), 0);
        }
        catch { /* ignore */ }

        ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: true, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: false, showAxisLine: false);
        try { ch.Axes(XlValue, XlPrimary).TickLabelPosition = XlTickLabelPositionNone; } catch { /* ignore */ }
    }

    private static void BindTornado(dynamic ch, dynamic ws, AuxPlacement aux, TornadoPlan plan, ThemeDefinition theme, string title)
    {
        var r1 = aux.StartRow + 1;
        var r2 = aux.StartRow + plan.Items.Count;
        dynamic catRng = ws.Range[ws.Cells[r1, aux.StartCol], ws.Cells[r2, aux.StartCol]];
        ch.ChartType = XlBarClustered;

        dynamic sLeft = ch.SeriesCollection().NewSeries();
        sLeft.Name = Convert.ToString(ws.Cells[aux.StartRow, aux.StartCol + 1].Value2) ?? "左侧";
        sLeft.XValues = catRng;
        sLeft.Values = ws.Range[ws.Cells[r1, aux.StartCol + 1], ws.Cells[r2, aux.StartCol + 1]];
        sLeft.Format.Fill.ForeColor.RGB = theme.SeriesRgb[0];
        sLeft.Format.Line.Visible = 0;
        ExcelChartThemeStyler.StyleDataLabels(sLeft, numberFormat: plan.AxisNumberFormat);

        dynamic sRight = ch.SeriesCollection().NewSeries();
        sRight.Name = Convert.ToString(ws.Cells[aux.StartRow, aux.StartCol + 2].Value2) ?? "右侧";
        sRight.XValues = catRng;
        sRight.Values = ws.Range[ws.Cells[r1, aux.StartCol + 2], ws.Cells[r2, aux.StartCol + 2]];
        sRight.Format.Fill.ForeColor.RGB = theme.AccentRgb.Length > 1 ? theme.AccentRgb[1] : theme.SeriesRgb[1];
        sRight.Format.Line.Visible = 0;
        ExcelChartThemeStyler.StyleDataLabels(sRight, numberFormat: plan.AxisNumberFormat);

        try
        {
            ch.ChartGroups(1).Overlap = 100;
            ch.ChartGroups(1).GapWidth = 65;
        }
        catch { /* ignore */ }

        ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, numberFormat: plan.AxisNumberFormat);
        try
        {
            ch.Axes(XlCategory, XlPrimary).TickLabelPosition = XlTickLabelPositionLow;
            ch.Axes(XlCategory, XlPrimary).ReversePlotOrder = true;
        }
        catch { /* ignore */ }
    }

    private static void BindQuadrant(dynamic ch, dynamic ws, AuxPlacement aux, QuadrantPlan plan, ThemeDefinition theme, string title)
    {
        var r1 = aux.StartRow + 1;
        var r2 = aux.StartRow + plan.Points.Count;
        ch.ChartType = XlXYScatter;

        dynamic sPts = ch.SeriesCollection().NewSeries();
        sPts.Name = "观测样本";
        sPts.XValues = ws.Range[ws.Cells[r1, aux.StartCol + 1], ws.Cells[r2, aux.StartCol + 1]];
        sPts.Values = ws.Range[ws.Cells[r1, aux.StartCol + 2], ws.Cells[r2, aux.StartCol + 2]];
        try
        {
            sPts.MarkerStyle = XlMarkerStyleCircle;
            sPts.MarkerSize = 8;
            sPts.MarkerForegroundColor = theme.SeriesRgb[0];
            sPts.MarkerBackgroundColor = theme.SeriesRgb[0];
        }
        catch { /* ignore */ }

        dynamic sV = ch.SeriesCollection().NewSeries();
        sV.ChartType = XlXYScatterLinesNoMarkers;
        sV.Name = $"X基准 ({plan.XCross:0.##})";
        sV.XValues = new object[] { plan.XCross, plan.XCross };
        sV.Values = new object[] { plan.YMin, plan.YMax };
        try { sV.Format.Line.ForeColor.RGB = theme.MutedRgb[0]; sV.Format.Line.DashStyle = MsoLineDash; } catch { /* ignore */ }

        dynamic sH = ch.SeriesCollection().NewSeries();
        sH.ChartType = XlXYScatterLinesNoMarkers;
        sH.Name = $"Y基准 ({plan.YCross:0.##})";
        sH.XValues = new object[] { plan.XMin, plan.XMax };
        sH.Values = new object[] { plan.YCross, plan.YCross };
        try { sH.Format.Line.ForeColor.RGB = theme.MutedRgb[0]; sH.Format.Line.DashStyle = MsoLineDash; } catch { /* ignore */ }

        ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: false);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: true, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: true);
        try
        {
            ch.Axes(XlCategory, XlPrimary).MinimumScale = plan.XMin;
            ch.Axes(XlCategory, XlPrimary).MaximumScale = plan.XMax;
            ch.Axes(XlCategory, XlPrimary).TickLabelPosition = XlTickLabelPositionLow;
            ch.Axes(XlValue, XlPrimary).MinimumScale = plan.YMin;
            ch.Axes(XlValue, XlPrimary).MaximumScale = plan.YMax;
            ch.Axes(XlValue, XlPrimary).TickLabelPosition = XlTickLabelPositionLow;
        }
        catch { /* ignore */ }
    }

    private static void BindLollipop(dynamic ch, dynamic ws, AuxPlacement aux, LollipopPlan plan, ThemeDefinition theme, string title)
    {
        var r1 = aux.StartRow + 1;
        var r2 = aux.StartRow + plan.Items.Count;
        ch.ChartType = XlXYScatter;
        dynamic xRng = ws.Range[ws.Cells[r1, aux.StartCol + 1], ws.Cells[r2, aux.StartCol + 1]];

        dynamic sDot = ch.SeriesCollection().NewSeries();
        sDot.Name = "数值";
        sDot.XValues = xRng;
        sDot.Values = ws.Range[ws.Cells[r1, aux.StartCol + 2], ws.Cells[r2, aux.StartCol + 2]];
        try
        {
            sDot.MarkerStyle = XlMarkerStyleCircle;
            sDot.MarkerSize = 9;
            sDot.MarkerForegroundColor = theme.SeriesRgb[0];
            sDot.MarkerBackgroundColor = theme.SeriesRgb[0];
            sDot.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludeBoth, XlErrorBarTypeCustom,
                ws.Range[ws.Cells[r1, aux.StartCol + 4], ws.Cells[r2, aux.StartCol + 4]],
                ws.Range[ws.Cells[r1, aux.StartCol + 3], ws.Cells[r2, aux.StartCol + 3]]);
            sDot.ErrorBars.EndStyle = XlNoCap;
            sDot.ErrorBars.Format.Line.ForeColor.RGB = theme.SeriesRgb[0];
            sDot.ErrorBars.Format.Line.Weight = 2.0f;
        }
        catch { /* ignore */ }
        ExcelChartThemeStyler.StyleDataLabels(sDot);

        dynamic sLbl = ch.SeriesCollection().NewSeries();
        sLbl.Name = "分类标签";
        sLbl.XValues = xRng;
        sLbl.Values = ws.Range[ws.Cells[r1, aux.StartCol + 5], ws.Cells[r2, aux.StartCol + 5]];
        try
        {
            sLbl.MarkerStyle = XlMarkerStyleNone;
            sLbl.HasDataLabels = true;
            sLbl.DataLabels.ShowValue = false;
            sLbl.DataLabels.ShowRange = true;
            sLbl.DataLabels.Format.TextFrame2.TextRange.InsertChartField(7,
                ws.Range[ws.Cells[r1, aux.StartCol], ws.Cells[r2, aux.StartCol]].Address(true, true, 1, true), 0);
        }
        catch { /* ignore */ }

        ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: false);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
        try { ch.Axes(XlCategory, XlPrimary).TickLabelPosition = XlTickLabelPositionNone; } catch { /* ignore */ }
    }

    private static string ColToLetter(int col)
    {
        var n = col;
        var s = string.Empty;
        while (n > 0)
        {
            var rem = (n - 1) % 26;
            s = (char)('A' + rem) + s;
            n = (n - 1) / 26;
        }
        return s;
    }
}
