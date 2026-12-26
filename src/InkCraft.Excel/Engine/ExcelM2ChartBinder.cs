using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using InkCraft.Core.Charts;
using InkCraft.Core.Data;
using InkCraft.Core.Design;
using InkCraft.Core.Formula;
using InkCraft.Core.Host;
using InkCraft.Core.Layout;
using InkCraft.Core.Metadata;
using InkCraft.Core.Styling;
using InkCraft.Excel.Poc2;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Engine;

public sealed class M2FormulaBlock
{
    public int StartColOffset { get; set; }
    public object[,] Formulas { get; set; } = new object[0, 0];
}

public sealed class M2BuiltPayload
{
    public object[,] Matrix { get; set; } = new object[0, 0];
    public List<SeriesRoleEntry> Roles { get; set; } = new();
    public string RefreshMode { get; set; } = "staticSnapshot";
    public SlopePlan? SlopePlan { get; set; }
    public StepPlan? StepPlan { get; set; }
    public BulletPlan? BulletPlan { get; set; }
    public GaugePlan? GaugePlan { get; set; }
    public PanelLayoutPlan? PanelPlan { get; set; }
    public bool PanelIsNumericX { get; set; }
    public string PanelSubtype { get; set; } = "line";
    public M2FormulaBlock? FormulaBlock { get; set; }
    public List<string> Warnings { get; } = new();
}

public static class ExcelM2ChartBinder
{
    private static readonly HashSet<string> M2AllTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        "slope", "step", "bullet", "gauge", "waffle", "panel"
    };

    private const int XlBarClustered = 57;
    private const int XlBarStacked = 58;
    private const int XlLineMarkers = 65;
    private const int XlXYScatter = -4169;
    private const int XlXYScatterLinesNoMarkers = 75;
    private const int XlPie = 5;
    private const int XlDoughnut = -4120;
    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlPrimary = 1;
    private const int XlSecondary = 2;
    private const int XlMarkerCircle = 8;
    private const int XlMarkerDiamond = 2;
    private const int XlCellValue = 1;
    private const int XlGreater = 5;
    private const int XlLessEqual = 8;

    private static int ColorUp => DesignTokens.Current.Semantic.SlopeUpBgr;
    private static int ColorDown => DesignTokens.Current.Semantic.SlopeDownBgr;
    private static int ColorFlat => DesignTokens.Current.Semantic.SlopeFlatBgr;
    private static int ColorBand1 => DesignTokens.Current.Semantic.BulletBand1Bgr;
    private static int ColorBand2 => DesignTokens.Current.Semantic.BulletBand2Bgr;
    private static int ColorBand3 => DesignTokens.Current.Semantic.BulletBand3Bgr;
    private static int ColorNeedle => DesignTokens.Current.Semantic.GaugeNeedleBgr;
    private static int ColorWhite => ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
    private static int ColorGaugeLow => DesignTokens.Current.Semantic.GaugeBand1Bgr;
    private static int ColorGaugeMid => DesignTokens.Current.Semantic.GaugeBand2Bgr;
    private static int ColorGaugeHigh => DesignTokens.Current.Semantic.GaugeBand3Bgr;
    private static int ColorWaffleEmpty => DesignTokens.Current.Semantic.WaffleEmptyBgr;

    public static bool IsM2BinderType(string chartType) => M2AllTypes.Contains(chartType ?? string.Empty);

    public static int GetMinCols(string chartType) =>
        (chartType ?? string.Empty).ToLowerInvariant() switch
        {
            "slope" or "panel" => 3,
            "step" => 2,
            "bullet" => 4,
            "gauge" or "waffle" => 1,
            _ => 2
        };

    public static int GetMinCleanRows(string chartType) =>
        (chartType ?? string.Empty).ToLowerInvariant() switch
        {
            "slope" or "bullet" or "gauge" or "waffle" => 1,
            _ => 2
        };

    public static int[] GetNumericCols(string chartType, int totalCols)
    {
        var t = (chartType ?? string.Empty).ToLowerInvariant();
        if (t == "slope") return totalCols >= 3 ? new[] { 1, 2 } : new[] { 1 };
        if (t == "step") return new[] { 0, 1 };
        if (t == "bullet" || t == "panel") return Enumerable.Range(1, Math.Max(1, totalCols - 1)).ToArray();
        if (t == "gauge") return totalCols == 1 ? new[] { 0 } : Enumerable.Range(1, totalCols - 1).ToArray();
        if (t == "waffle") return totalCols >= 2 ? new[] { 1 } : new[] { 0 };
        return totalCols >= 2 ? new[] { 1 } : new[] { 0 };
    }

    public static M2BuiltPayload BuildPayload(
        string chartType,
        SanitizedTableResult sanitized,
        string sourceSheetName,
        GridRect sourceRect,
        bool hasHeader,
        CreateChartRequest req)
    {
        switch ((chartType ?? string.Empty).ToLowerInvariant())
        {
            case "slope":
            {
                var items = sanitized.CleanRows.Select(r => new SlopeItemInput
                {
                    Name = Convert.ToString(r[0]) ?? string.Empty,
                    StartValue = Convert.ToDouble(r[1], CultureInfo.InvariantCulture),
                    EndValue = Convert.ToDouble(r[2], CultureInfo.InvariantCulture)
                }).ToList();
                var res = SlopeCalculator.Calculate(items);
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var m = new object[p.Items.Count + 1, 5];
                m[0, 0] = "类别";
                m[0, 1] = sanitized.Headers.Count > 1 && !string.IsNullOrWhiteSpace(sanitized.Headers[1]) ? sanitized.Headers[1] : "期初";
                m[0, 2] = sanitized.Headers.Count > 2 && !string.IsNullOrWhiteSpace(sanitized.Headers[2]) ? sanitized.Headers[2] : "期末";
                m[0, 3] = "差值";
                m[0, 4] = "方向";
                for (var i = 0; i < p.Items.Count; i++)
                {
                    m[i + 1, 0] = p.Items[i].Name;
                    m[i + 1, 1] = p.Items[i].StartValue;
                    m[i + 1, 2] = p.Items[i].EndValue;
                    m[i + 1, 3] = p.Items[i].Delta;
                    m[i + 1, 4] = p.Items[i].Direction;
                }
                return new M2BuiltPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot", SlopePlan = p };
            }

            case "step":
            {
                var mode = string.Equals(req.StepMode, "step-before", StringComparison.OrdinalIgnoreCase)
                    ? StepMode.StepBefore
                    : StepMode.StepAfter;
                var pts = sanitized.CleanRows.Select(r => new StepPointInput
                {
                    X = Convert.ToDouble(r[0], CultureInfo.InvariantCulture),
                    Y = Convert.ToDouble(r[1], CultureInfo.InvariantCulture)
                }).ToList();
                var res = StepCalculator.Calculate(pts, new StepOptions { Mode = mode });
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var m = new object[p.ExpandedPoints.Count + 1, 2];
                m[0, 0] = sanitized.Headers.Count > 0 && !string.IsNullOrWhiteSpace(sanitized.Headers[0]) ? sanitized.Headers[0] : "X";
                m[0, 1] = sanitized.Headers.Count > 1 && !string.IsNullOrWhiteSpace(sanitized.Headers[1]) ? sanitized.Headers[1] : "阶梯值";
                for (var i = 0; i < p.ExpandedPoints.Count; i++)
                {
                    m[i + 1, 0] = p.ExpandedPoints[i].X;
                    m[i + 1, 1] = p.ExpandedPoints[i].Y;
                }
                return new M2BuiltPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot", StepPlan = p };
            }

            case "bullet":
            {
                var cols = sanitized.Headers.Count;
                var items = sanitized.CleanRows.Select(r =>
                {
                    var actual = Convert.ToDouble(r[1], CultureInfo.InvariantCulture);
                    var target = Convert.ToDouble(r[2], CultureInfo.InvariantCulture);
                    var poor = cols >= 4 ? Convert.ToDouble(r[3], CultureInfo.InvariantCulture) : Math.Max(0, target * 0.6);
                    var med = cols >= 5 ? Convert.ToDouble(r[4], CultureInfo.InvariantCulture) : Math.Max(poor + 1, target * 0.85);
                    var good = cols >= 6 ? Convert.ToDouble(r[5], CultureInfo.InvariantCulture) : Math.Max(med + 1, Math.Max(actual, target) * 1.15);
                    return new BulletItemInput
                    {
                        Name = Convert.ToString(r[0]) ?? string.Empty,
                        Actual = actual,
                        Target = target,
                        Poor = poor,
                        Medium = med,
                        Good = good
                    };
                }).ToList();
                var res = BulletCalculator.Calculate(items);
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var m = new object[p.Rows.Count + 1, 7];
                m[0, 0] = "指标"; m[0, 1] = "差(Band1)"; m[0, 2] = "中(Band2)"; m[0, 3] = "优(Band3)";
                m[0, 4] = "实际值"; m[0, 5] = "目标值"; m[0, 6] = "目标Y";
                var f = new object[p.Rows.Count, 5];
                var dataStartRow = sourceRect.StartRow + (hasHeader ? 1 : 0);

                for (var i = 0; i < p.Rows.Count; i++)
                {
                    var row = p.Rows[i];
                    m[i + 1, 0] = row.Name;
                    m[i + 1, 1] = row.Band1Width;
                    m[i + 1, 2] = row.Band2Width;
                    m[i + 1, 3] = row.Band3Width;
                    m[i + 1, 4] = row.Actual;
                    m[i + 1, 5] = row.Target;
                    m[i + 1, 6] = i + 1;

                    var sr = dataStartRow + i;
                    var cAct = CellRef(sourceSheetName, sr, sourceRect.StartCol + 1);
                    var cTgt = CellRef(sourceSheetName, sr, sourceRect.StartCol + 2);
                    var cPoor = cols >= 4 ? CellRef(sourceSheetName, sr, sourceRect.StartCol + 3) : row.Band1Width.ToString(CultureInfo.InvariantCulture);
                    var cMed = cols >= 5 ? CellRef(sourceSheetName, sr, sourceRect.StartCol + 4) : (row.Band1Width + row.Band2Width).ToString(CultureInfo.InvariantCulture);
                    var cGood = cols >= 6 ? CellRef(sourceSheetName, sr, sourceRect.StartCol + 5) : (row.Band1Width + row.Band2Width + row.Band3Width).ToString(CultureInfo.InvariantCulture);
                    f[i, 0] = $"=MAX(0,{cPoor})";
                    f[i, 1] = $"=MAX(0,{cMed}-{cPoor})";
                    f[i, 2] = $"=MAX(0,{cGood}-{cMed})";
                    f[i, 3] = $"={cAct}";
                    f[i, 4] = $"={cTgt}";
                }

                var expectedDataRows = Math.Max(0, sourceRect.Rows - (hasHeader ? 1 : 0));
                var hasSkippedRows = sanitized.CleanRows.Count != expectedDataRows;
                var bp = new M2BuiltPayload
                {
                    Matrix = m,
                    Roles = res.SeriesRoles,
                    RefreshMode = hasSkippedRows ? "staticSnapshot" : "liveFormula",
                    BulletPlan = p,
                    FormulaBlock = hasSkippedRows ? null : new M2FormulaBlock { StartColOffset = 1, Formulas = f }
                };
                if (hasSkippedRows)
                {
                    bp.Warnings.Add("源选区包含空行或无效行，子弹图已安全降级为静态快照模式以避免公式行号错位。");
                }
                foreach (var w in res.Warnings) bp.Warnings.Add(w.Message);
                return bp;
            }

            case "gauge":
            {
                var row = sanitized.CleanRows[0];
                var cols = row.Length;
                var current = cols == 1 ? Convert.ToDouble(row[0], CultureInfo.InvariantCulture) : Convert.ToDouble(row[1], CultureInfo.InvariantCulture);
                var min = cols >= 4 ? Convert.ToDouble(row[2], CultureInfo.InvariantCulture) : 0.0;
                var max = cols >= 4 ? Convert.ToDouble(row[3], CultureInfo.InvariantCulture) : 1.0;
                var thresholds = new List<double>();
                if (cols >= 6)
                {
                    thresholds.Add(Convert.ToDouble(row[4], CultureInfo.InvariantCulture));
                    thresholds.Add(Convert.ToDouble(row[5], CultureInfo.InvariantCulture));
                }
                if (cols >= 8)
                {
                    thresholds.Add(Convert.ToDouble(row[6], CultureInfo.InvariantCulture));
                    thresholds.Add(Convert.ToDouble(row[7], CultureInfo.InvariantCulture));
                }
                if (req.GaugeSegments == 5 && thresholds.Count < 4 && max > min)
                {
                    thresholds.Clear();
                    var span = max - min;
                    thresholds.Add(min + span * 0.2);
                    thresholds.Add(min + span * 0.4);
                    thresholds.Add(min + span * 0.6);
                    thresholds.Add(min + span * 0.8);
                }
                var res = GaugeCalculator.Calculate(new GaugeInput { Current = current, Min = min, Max = max, Thresholds = thresholds });
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var p = res.Value!;
                var rowCount = Math.Max(p.DonutSlices.Count, p.PointerSlices.Count);
                var m = new object[rowCount + 1, 3];
                m[0, 0] = "分段"; m[0, 1] = "底环切片"; m[0, 2] = "指针切片";
                for (var i = 0; i < rowCount; i++)
                {
                    m[i + 1, 0] = i < p.BandCount ? $"区间{i + 1}" : (i == p.BandCount ? "下半透明" : $"指针{i + 1}");
                    m[i + 1, 1] = i < p.DonutSlices.Count ? (object)p.DonutSlices[i] : string.Empty;
                    m[i + 1, 2] = i < p.PointerSlices.Count ? (object)p.PointerSlices[i] : string.Empty;
                }
                var gp = new M2BuiltPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot", GaugePlan = p };
                foreach (var w in res.Warnings) gp.Warnings.Add(w.Message);
                return gp;
            }

            case "panel":
            {
                var numericXs = new List<double>();
                var isNumericX = true;
                foreach (var r in sanitized.CleanRows)
                {
                    if (double.TryParse(Convert.ToString(r[0], CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out var xv)
                        && !double.IsNaN(xv) && !double.IsInfinity(xv))
                    {
                        numericXs.Add(xv);
                    }
                    else
                    {
                        isNumericX = false;
                        break;
                    }
                }
                var xValues = isNumericX
                    ? numericXs.ToArray()
                    : Enumerable.Range(1, sanitized.CleanRows.Count).Select(v => (double)v).ToArray();
                var seriesInputs = new List<PanelSeriesInput>();
                for (var c = 1; c < sanitized.Headers.Count; c++)
                {
                    var colIdx = c;
                    seriesInputs.Add(new PanelSeriesInput
                    {
                        Name = string.IsNullOrWhiteSpace(sanitized.Headers[c]) ? $"系列{c}" : sanitized.Headers[c],
                        Values = sanitized.CleanRows.Select(r => Convert.ToDouble(r[colIdx], CultureInfo.InvariantCulture)).ToArray()
                    });
                }
                int? colsOverride = req.PanelColumns > 0 ? req.PanelColumns : null;
                var res = PanelLayoutCalculator.Calculate(xValues, seriesInputs, overrideCols: colsOverride);
                if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
                var m = new object[sanitized.CleanRows.Count + 1, seriesInputs.Count + 1];
                m[0, 0] = sanitized.Headers.Count > 0 && !string.IsNullOrWhiteSpace(sanitized.Headers[0]) ? sanitized.Headers[0] : "X";
                for (var c = 0; c < seriesInputs.Count; c++) m[0, c + 1] = seriesInputs[c].Name;
                for (var r = 0; r < sanitized.CleanRows.Count; r++)
                {
                    m[r + 1, 0] = isNumericX ? (object)xValues[r] : (Convert.ToString(sanitized.CleanRows[r][0]) ?? (r + 1).ToString(CultureInfo.InvariantCulture));
                    for (var c = 0; c < seriesInputs.Count; c++) m[r + 1, c + 1] = seriesInputs[c].Values[r];
                }
                var pp = new M2BuiltPayload
                {
                    Matrix = m,
                    Roles = res.SeriesRoles,
                    RefreshMode = "staticSnapshot",
                    PanelPlan = res.Value,
                    PanelIsNumericX = isNumericX,
                    PanelSubtype = string.IsNullOrWhiteSpace(req.PanelSubtype) ? "line" : req.PanelSubtype
                };
                foreach (var w in res.Warnings) pp.Warnings.Add(w.Message);
                return pp;
            }

            default:
                throw new InvalidOperationException($"[{ErrorCodes.UnsupportedObjectType}] Unsupported M2 chart type: {chartType}");
        }
    }

    public static void BindChart(dynamic chartObj, string chartType, AuxPlacement aux, M2BuiltPayload payload, string themeId, string title)
    {
        dynamic ch = chartObj.Chart;
        dynamic ws = aux.Sheet;
        var theme = ThemeRegistry.GetTheme(themeId);

        while (Convert.ToInt32(ch.SeriesCollection().Count) > 0) ch.SeriesCollection(1).Delete();

        switch ((chartType ?? string.Empty).ToLowerInvariant())
        {
            case "slope":
            {
                var p = payload.SlopePlan!;
                ch.ChartType = XlLineMarkers;
                dynamic xRng = ws.Range[ws.Cells[aux.StartRow, aux.StartCol + 1], ws.Cells[aux.StartRow, aux.StartCol + 2]];
                for (var i = 0; i < p.Items.Count; i++)
                {
                    var it = p.Items[i];
                    var r = aux.StartRow + 1 + i;
                    dynamic s = ch.SeriesCollection().NewSeries();
                    s.Name = it.Name;
                    s.XValues = xRng;
                    s.Values = ws.Range[ws.Cells[r, aux.StartCol + 1], ws.Cells[r, aux.StartCol + 2]];
                    var rgb = it.Direction == "up" ? ColorUp : (it.Direction == "down" ? ColorDown : ColorFlat);
                    s.Format.Line.ForeColor.RGB = rgb;
                    s.Format.Line.Weight = it.Direction == "flat" ? 1.5f : 2.25f;
                    try
                    {
                        s.MarkerStyle = XlMarkerCircle;
                        s.MarkerSize = 6;
                        s.MarkerForegroundColor = rgb;
                        s.MarkerBackgroundColor = rgb;
                    }
                    catch { /* ignore */ }
                    ExcelChartThemeStyler.StyleDataLabels(s);
                    if (ExcelChartThemeStyler.ShowDataLabelsByDefault)
                    {
                        try
                        {
                            s.Points(1).DataLabel.Position = -4131; // xlLabelPositionLeft
                            s.Points(2).DataLabel.Position = -4152; // xlLabelPositionRight
                        }
                        catch { /* ignore */ }
                    }
                }
                ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: true);
                ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
                ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
                break;
            }

            case "step":
            {
                var p = payload.StepPlan!;
                var r1 = aux.StartRow + 1;
                var r2 = aux.StartRow + p.ExpandedPoints.Count;
                ch.ChartType = XlXYScatterLinesNoMarkers;
                dynamic s = ch.SeriesCollection().NewSeries();
                s.Name = title;
                s.XValues = ws.Range[ws.Cells[r1, aux.StartCol], ws.Cells[r2, aux.StartCol]];
                s.Values = ws.Range[ws.Cells[r1, aux.StartCol + 1], ws.Cells[r2, aux.StartCol + 1]];
                s.Format.Line.ForeColor.RGB = theme.SeriesRgb[0];
                s.Format.Line.Weight = 2.25f;
                ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: false);
                ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
                ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
                break;
            }

            case "bullet":
            {
                var p = payload.BulletPlan!;
                var r1 = aux.StartRow + 1;
                var r2 = aux.StartRow + p.Rows.Count;
                dynamic catRng = ws.Range[ws.Cells[r1, aux.StartCol], ws.Cells[r2, aux.StartCol]];
                ch.ChartType = XlBarStacked;

                int[] bandColors = { ColorBand1, ColorBand2, ColorBand3 };
                string[] bandNames = { "差", "中", "优" };
                for (var b = 0; b < 3; b++)
                {
                    dynamic sb = ch.SeriesCollection().NewSeries();
                    sb.ChartType = XlBarStacked;
                    sb.Name = bandNames[b];
                    sb.XValues = catRng;
                    sb.Values = ws.Range[ws.Cells[r1, aux.StartCol + 1 + b], ws.Cells[r2, aux.StartCol + 1 + b]];
                    sb.Format.Fill.ForeColor.RGB = bandColors[b];
                    sb.Format.Line.Visible = 0;
                }
                try
                {
                    ch.ChartGroups(1).GapWidth = 40;
                    ch.ChartGroups(1).Overlap = 100;
                }
                catch { /* ignore */ }

                // Live Excel 2024 COM forbids xlBarStacked + xlXYScatter (0xB0D70194).
                // Use Secondary xlBarClustered (Overlap=100, GapWidth=180) for narrow Actual bar + Target ErrorBar vertical cap.
                dynamic sAct = ch.SeriesCollection().NewSeries();
                sAct.Name = "实际值";
                sAct.XValues = catRng;
                sAct.Values = ws.Range[ws.Cells[r1, aux.StartCol + 4], ws.Cells[r2, aux.StartCol + 4]];
                sAct.AxisGroup = XlSecondary;
                try { sAct.ChartType = XlBarClustered; } catch { /* ignore */ }
                sAct.Format.Fill.ForeColor.RGB = theme.SeriesRgb[0];
                sAct.Format.Line.Visible = 0;
                ExcelChartThemeStyler.StyleDataLabels(sAct, position: 2);

                dynamic sTgt = ch.SeriesCollection().NewSeries();
                sTgt.Name = "目标值";
                sTgt.XValues = catRng;
                sTgt.Values = ws.Range[ws.Cells[r1, aux.StartCol + 5], ws.Cells[r2, aux.StartCol + 5]];
                sTgt.AxisGroup = XlSecondary;
                try { sTgt.ChartType = XlBarClustered; } catch { /* ignore */ }
                sTgt.Format.Fill.Visible = 0;
                sTgt.Format.Line.Visible = 0;
                try
                {
                    var capWidth = DesignTokens.ComputeBulletTargetCapWidth(p.AxisMax);
                    sTgt.ErrorBar(1, 1, 1, capWidth, capWidth); // XlErrorBarDirectionY, Both, FixedValue
                    sTgt.ErrorBars.EndStyle = 1; // xlCap
                    sTgt.ErrorBars.Format.Line.ForeColor.RGB = theme.AlertRgb;
                    sTgt.ErrorBars.Format.Line.Weight = 2.75f;
                }
                catch { /* ignore */ }
                try
                {
                    ch.ChartGroups(2).Overlap = 100;
                    ch.ChartGroups(2).GapWidth = 180;
                }
                catch { /* ignore */ }

                ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: true);
                ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
                ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
                try
                {
                    ch.Axes(XlValue, XlPrimary).MinimumScale = 0.0;
                    ch.Axes(XlValue, XlPrimary).MaximumScale = p.AxisMax;
                    dynamic secVal = ch.Axes(XlValue, XlSecondary);
                    secVal.MinimumScale = 0.0;
                    secVal.MaximumScale = p.AxisMax;
                    secVal.TickLabelPosition = -4142; // xlTickLabelPositionNone (avoid duplicate top axis)
                    secVal.MajorTickMark = -4142;
                    secVal.MinorTickMark = -4142;
                    secVal.Format.Line.Visible = 0;
                }
                catch { /* ignore */ }
                break;
            }

            case "gauge":
            {
                var p = payload.GaugePlan!;
                var r1 = aux.StartRow + 1;
                var rDonutEnd = aux.StartRow + p.DonutSlices.Count;
                var rPtrEnd = aux.StartRow + p.PointerSlices.Count;
                ch.ChartType = XlDoughnut;

                dynamic sDonut = ch.SeriesCollection().NewSeries();
                sDonut.ChartType = XlDoughnut;
                sDonut.Name = "刻度区间";
                sDonut.Values = ws.Range[ws.Cells[r1, aux.StartCol + 1], ws.Cells[rDonutEnd, aux.StartCol + 1]];
                try
                {
                    ch.ChartGroups(1).FirstSliceAngle = (int)p.FirstSliceAngle;
                    ch.ChartGroups(1).DoughnutHoleSize = 62;
                }
                catch { /* ignore */ }

                int[] palette = p.BandCount == 1
                    ? new[] { theme.SeriesRgb[0] }
                    : p.BandCount == 3
                        ? new[] { ColorGaugeLow, ColorGaugeMid, ColorGaugeHigh }
                        : new[] { ColorGaugeLow, ColorGaugeMid, ColorBand1, theme.SeriesRgb[0], ColorGaugeHigh };
                for (var i = 0; i < p.BandCount; i++)
                {
                    try { sDonut.Points(i + 1).Format.Fill.ForeColor.RGB = palette[i % palette.Length]; } catch { /* ignore */ }
                }
                try
                {
                    dynamic bottomPt = sDonut.Points(p.DonutSlices.Count);
                    bottomPt.Format.Fill.Visible = 0;
                    bottomPt.Format.Line.Visible = 0;
                }
                catch { /* ignore */ }

                dynamic sPtr = ch.SeriesCollection().NewSeries();
                sPtr.Name = "指针";
                sPtr.Values = ws.Range[ws.Cells[r1, aux.StartCol + 2], ws.Cells[rPtrEnd, aux.StartCol + 2]];
                sPtr.AxisGroup = XlSecondary;
                sPtr.ChartType = XlPie;
                try
                {
                    ch.ChartGroups(2).FirstSliceAngle = (int)p.FirstSliceAngle;
                    sPtr.Points(1).Format.Fill.Visible = 0;
                    sPtr.Points(1).Format.Line.Visible = 0;
                    sPtr.Points(2).Format.Fill.ForeColor.RGB = ColorNeedle;
                    sPtr.Points(2).Format.Line.ForeColor.RGB = ColorNeedle;
                    sPtr.Points(3).Format.Fill.Visible = 0;
                    sPtr.Points(3).Format.Line.Visible = 0;
                }
                catch { /* ignore */ }

                var pctText = $"{Math.Round(p.ClampedPct * 1000.0) / 10.0:0.#}%";
                var dispText = p.DisplayValue.ToString("0.##", CultureInfo.InvariantCulture);
                var gaugeTitle = payload.Warnings.Count > 0
                    ? $"{title}（实测 {dispText} · 指针钳位 {pctText}）"
                    : $"{title}（{dispText} / {pctText}）";
                ExcelChartThemeStyler.ApplyBaseStyle(ch, gaugeTitle, 13.5f, showLegend: false);
                break;
            }
        }
    }

    public static EngineActionResult CreateWaffleRangeVisual(
        object wbObj,
        object sheetObj,
        SanitizedTableResult sanitized,
        string id,
        string themeId,
        bool useDedicatedSheet,
        string? titleOverride)
    {
        dynamic wb = wbObj;
        dynamic sheet = sheetObj;
        var row = sanitized.CleanRows[0];
        var pct = row.Length >= 2
            ? Convert.ToDouble(row[1], CultureInfo.InvariantCulture)
            : Convert.ToDouble(row[0], CultureInfo.InvariantCulture);

        var res = WaffleCalculator.Calculate(pct);
        if (!res.Success || res.Value == null)
        {
            return new EngineActionResult
            {
                Success = false,
                ErrorCode = res.ErrorCode ?? ErrorCodes.InvalidNumericOrDomainValue,
                Message = res.ErrorMessage ?? "华夫饼图数值非法。"
            };
        }

        var plan = res.Value;
        var theme = ThemeRegistry.GetTheme(themeId);
        dynamic targetSheet = useDedicatedSheet ? ExcelAuxAreaWriter.GetOrCreateSheet(wb, "_InkCraft_Data") : sheet;

        var usedLastRow = 0;
        var usedLastCol = 0;
        try
        {
            dynamic ur = targetSheet.UsedRange;
            usedLastRow = Convert.ToInt32(ur.Row) + Convert.ToInt32(ur.Rows.Count) - 1;
            usedLastCol = Convert.ToInt32(ur.Column) + Convert.ToInt32(ur.Columns.Count) - 1;
        }
        catch { /* ignore */ }

        // Review Focus #4 & Important #2:
        // - Same-sheet: place >= 2 blank rows below UsedRange AND strictly right of UsedRange columns so NEITHER row heights NOR column widths of user tables are ever altered!
        // - Dedicated sheet: place strictly right of any existing aux columns (or col 1 if empty) to avoid narrowing existing aux tables.
        var startRow = useDedicatedSheet ? (usedLastRow > 0 ? usedLastRow + 2 : 1) : usedLastRow + 3;
        var startCol = usedLastCol > 0 ? usedLastCol + 2 : 1;

        var label = !string.IsNullOrWhiteSpace(titleOverride)
            ? titleOverride!
            : (row.Length >= 2 ? Convert.ToString(row[0]) ?? "完成率" : (sanitized.Headers.Count > 0 ? sanitized.Headers[0] : "完成率"));

        dynamic titleCell = targetSheet.Cells[startRow, startCol];
        titleCell.Value2 = $"{label}（{plan.HighlightCount}%）";
        try { titleCell.Font.Bold = true; titleCell.Font.Size = 11; } catch { /* ignore */ }

        var gridTop = startRow + 1;
        var gridBottom = gridTop + 9;
        var gridLeft = startCol;
        var gridRight = startCol + 9;

        var boxGrid = new object[10, 10];
        for (var r = 0; r < 10; r++)
        {
            for (var c = 0; c < 10; c++) boxGrid[r, c] = plan.Grid[r, c];
        }

        dynamic gridRange = targetSheet.Range[targetSheet.Cells[gridTop, gridLeft], targetSheet.Cells[gridBottom, gridRight]];
        gridRange.Value2 = boxGrid;
        try
        {
            gridRange.NumberFormat = ";;;";
            gridRange.Rows.RowHeight = 18;
            gridRange.Columns.ColumnWidth = 2.6;
            gridRange.Borders.Color = ColorWhite;
            gridRange.Borders.Weight = 2;
        }
        catch { /* ignore */ }

        try
        {
            gridRange.FormatConditions.Delete();
            dynamic fcHi = gridRange.FormatConditions.Add(XlCellValue, XlLessEqual, $"={plan.HighlightCount}");
            fcHi.Interior.Color = theme.SeriesRgb[0];
            fcHi.Font.Color = theme.SeriesRgb[0];
            dynamic fcLo = gridRange.FormatConditions.Add(XlCellValue, XlGreater, $"={plan.HighlightCount}");
            fcLo.Interior.Color = ColorWaffleEmpty;
            fcLo.Font.Color = ColorWaffleEmpty;
        }
        catch { /* ignore */ }

        for (var r = 0; r < 10; r++)
        {
            for (var c = 0; c < 10; c++)
            {
                try
                {
                    targetSheet.Cells[gridTop + r, gridLeft + c].Interior.Color =
                        plan.Grid[r, c] <= plan.HighlightCount ? theme.SeriesRgb[0] : ColorWaffleEmpty;
                }
                catch { /* ignore */ }
            }
        }

        var targetName = Convert.ToString(targetSheet.Name) ?? string.Empty;
        var fullAddr = $"${ColToLetters(gridLeft)}${startRow}:${ColToLetters(gridRight)}${gridBottom}";
        var refersTo = $"={SheetNameEscaper.BuildRangeRef(targetName, fullAddr)}";
        var definedName = $"_InkCraft_Range_{id}";
        try
        {
            wb.Names.Add(Name: definedName, RefersTo: refersTo);
        }
        catch
        {
            try { wb.Names.Add(definedName, refersTo); } catch { /* ignore */ }
        }

        return new EngineActionResult
        {
            Success = true,
            Message = $"已生成华夫饼图（{plan.HighlightCount}%，已绑定命名区域 {definedName}，落位于 {targetName}!{fullAddr}）。"
        };
    }

    public static EngineActionResult CreatePanelChartGroup(
        object sheetObj,
        AuxPlacement aux,
        M2BuiltPayload payload,
        List<CanvasRect> occupied,
        InkCraftMetadata templateMeta,
        string themeId,
        string presetId)
    {
        dynamic sheet = sheetObj;
        dynamic ws = aux.Sheet;
        var plan = payload.PanelPlan!;
        var theme = ThemeRegistry.GetTheme(themeId);

        var totalW = plan.GridCols * 240.0 + Math.Max(0, plan.GridCols - 1) * 12.0;
        var totalH = plan.GridRows * 160.0 + Math.Max(0, plan.GridRows - 1) * 12.0;
        var anchor = CanvasLayoutEngine.FindSlot(new CanvasRect(340.0, 16.0, totalW, totalH), occupied, presetId);
        var memberIds = plan.Subplots.Select((_, i) => $"{plan.GroupId}_P{i + 1}").ToList();

        var r1 = aux.StartRow + 1;
        var r2 = aux.StartRow + aux.Rows - 1;
        dynamic xRng = ws.Range[ws.Cells[r1, aux.StartCol], ws.Cells[r2, aux.StartCol]];

        for (var i = 0; i < plan.Subplots.Count; i++)
        {
            var sp = plan.Subplots[i];
            dynamic co = sheet.ChartObjects().Add(
                anchor.LeftPt + sp.LeftPt,
                anchor.TopPt + sp.TopPt,
                sp.WidthPt,
                sp.HeightPt);
            dynamic ch = co.Chart;
            while (Convert.ToInt32(ch.SeriesCollection().Count) > 0) ch.SeriesCollection(1).Delete();
            var subtype = (payload.PanelSubtype ?? "line").ToLowerInvariant();
            ch.ChartType = subtype switch
            {
                "column" => 51,
                "area" => 76,
                _ => payload.PanelIsNumericX ? XlXYScatterLinesNoMarkers : XlLineMarkers
            };

            dynamic s = ch.SeriesCollection().NewSeries();
            s.Name = sp.Name;
            s.XValues = xRng;
            s.Values = ws.Range[ws.Cells[r1, aux.StartCol + 1 + i], ws.Cells[r2, aux.StartCol + 1 + i]];
            var rgb = theme.SeriesRgb[i % theme.SeriesRgb.Length];
            if (subtype is "column" or "area")
            {
                try { s.Format.Fill.ForeColor.RGB = rgb; s.Format.Line.Visible = 0; } catch { /* ignore */ }
            }
            else
            {
                s.Format.Line.ForeColor.RGB = rgb;
                s.Format.Line.Weight = 2.0f;
            }

            ExcelChartThemeStyler.ApplyBaseStyle(ch, sp.Name, 11.5f, showLegend: false);
            ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
            ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);

            try
            {
                ch.Axes(XlValue, XlPrimary).MinimumScale = plan.YMin;
                ch.Axes(XlValue, XlPrimary).MaximumScale = plan.YMax;
                if (payload.PanelIsNumericX && subtype == "line")
                {
                    ch.Axes(XlCategory, XlPrimary).MinimumScale = plan.XMin;
                    ch.Axes(XlCategory, XlPrimary).MaximumScale = plan.XMax;
                }
            }
            catch { /* ignore */ }

            var subMeta = new InkCraftMetadata
            {
                SchemaVersion = templateMeta.SchemaVersion,
                Id = memberIds[i],
                ObjectModel = "ChartGroup",
                ChartType = "panel",
                GroupId = plan.GroupId,
                MemberIds = new List<string>(memberIds),
                SourceSheet = templateMeta.SourceSheet,
                SourceRange = templateMeta.SourceRange,
                AuxMode = templateMeta.AuxMode,
                AuxSheet = templateMeta.AuxSheet,
                AuxRange = templateMeta.AuxRange,
                RefreshMode = templateMeta.RefreshMode,
                SeriesRoles = new List<SeriesRoleEntry>(templateMeta.SeriesRoles),
                Params = templateMeta.Params,
                SourceFingerprint = templateMeta.SourceFingerprint,
                SourceRows = templateMeta.SourceRows,
                SourceCols = templateMeta.SourceCols,
                ThemeId = themeId,
                CanvasPreset = presetId
            };
            co.ShapeRange.AlternativeText = MetadataEnvelope.AppendOrReplace(string.Empty, subMeta);
        }

        var res = new EngineActionResult
        {
            Success = true,
            Message = $"已生成面板图组（共 {plan.Subplots.Count} 张子图，已锁定全局纵轴 [{plan.YMin}, {plan.YMax}]，组 ID {plan.GroupId}）。"
        };
        res.Warnings.AddRange(payload.Warnings);
        return res;
    }

    private static string ColToLetters(int col)
    {
        var n = col;
        var outStr = string.Empty;
        while (n > 0)
        {
            var rem = (n - 1) % 26;
            outStr = (char)('A' + rem) + outStr;
            n = (n - 1) / 26;
        }
        return outStr;
    }

    private static string CellRef(string sheetName, int row, int col) =>
        SheetNameEscaper.BuildRangeRef(sheetName, $"${ColToLetters(col)}${row}");
}
