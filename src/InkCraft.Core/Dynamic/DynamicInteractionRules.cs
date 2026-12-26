using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using InkCraft.Core.Data;
using InkCraft.Core.Formula;
using InkCraft.Core.Host;

namespace InkCraft.Core.Dynamic;

public sealed class DynamicNameSpec
{
    public string DefinedName { get; set; } = string.Empty;
    public string RefersToFormula { get; set; } = string.Empty;
    public string ColumnLetter { get; set; } = string.Empty;
    public bool IsNumeric { get; set; }
}

public sealed class NaBreakEligibility
{
    public bool IsEligible { get; set; }
    public string? ErrorCode { get; set; }
    public string Reason { get; set; } = string.Empty;
}

public sealed class ControlLinkPlan
{
    public List<string> MetricNames { get; } = new();
    public string DefaultMetric { get; set; } = string.Empty;
    public string ValidationListFormula { get; set; } = string.Empty;
    public string ControlCellAddress { get; set; } = string.Empty;
    public List<string> RowCategoryFormulas { get; } = new();
    public List<string> RowValueFormulas { get; } = new();
}

/// <summary>
/// Pure, deterministic M3 Dynamic Interaction rules shared by Excel and WPS.
/// All generated formulas use non-volatile Excel 2016-365 & WPS universal functions (INDEX+MATCH, IF/ISERROR/ISBLANK/NA).
/// </summary>
public static class DynamicInteractionRules
{
    private const int ExcelMaxRow = 1048576;

    // Only 2D non-stacked Line and XY Scatter charts render #N/A cleanly without dropping to zero
    private static readonly HashSet<int> EligibleNaBreakChartTypes = new()
    {
        4,      // xlLine
        65,     // xlLineMarkers
        -4169,  // xlXYScatter
        72,     // xlXYScatterSmooth
        73,     // xlXYScatterSmoothNoMarkers
        74,     // xlXYScatterLines
        75      // xlXYScatterLinesNoMarkers
    };

    /// <summary>
    /// Parses a standard Excel/WPS =SERIES(name, xRef, yRef, order) formula to extract
    /// the sheet name and bounding A1 rectangle covering both X and Y ranges for dual-entry BindTable/ControlLink.
    /// </summary>
    public static bool TryParseSeriesSourceRange(string? seriesFormula, out string sheetName, out string a1Range)
    {
        sheetName = string.Empty;
        a1Range = string.Empty;
        if (string.IsNullOrWhiteSpace(seriesFormula)) return false;
        var m = System.Text.RegularExpressions.Regex.Matches(
            seriesFormula!,
            @"(?:'((?:[^']|'')+)'|([A-Za-z0-9_\u4e00-\u9fa5]+))!(\$?[A-Za-z]+\$?\d+:\$?[A-Za-z]+\$?\d+)");
        if (m.Count == 0) return false;
        var last = m[m.Count - 1];
        sheetName = !string.IsNullOrEmpty(last.Groups[1].Value)
            ? last.Groups[1].Value.Replace("''", "'")
            : last.Groups[2].Value;
        a1Range = last.Groups[3].Value;
        return !string.IsNullOrEmpty(sheetName) && !string.IsNullOrEmpty(a1Range);
    }

    public static string ColumnIndexToLetter(int colIndex)
    {
        var n = Math.Max(1, colIndex);
        var sb = new StringBuilder();
        while (n > 0)
        {
            var rem = (n - 1) % 26;
            sb.Insert(0, (char)('A' + rem));
            n = (n - 1) / 26;
        }
        return sb.ToString();
    }

    public static string BuildTableName(string id)
    {
        var cleaned = Regex.Replace(id ?? string.Empty, @"[^A-Za-z0-9_]+", "_").Trim('_');
        if (string.IsNullOrEmpty(cleaned)) cleaned = "Data";
        return $"InkCraft_Tbl_{cleaned}";
    }

    public static string BuildSafeDefinedName(string prefix, string id, string suffix)
    {
        var cleanedId = Regex.Replace(id ?? string.Empty, @"[^A-Za-z0-9_]+", "_").Trim('_');
        if (string.IsNullOrEmpty(cleanedId)) cleanedId = "1";
        var cleanedSuffix = Regex.Replace(suffix ?? string.Empty, @"[^A-Za-z0-9_]+", "_").Trim('_');
        return string.IsNullOrEmpty(cleanedSuffix)
            ? $"{prefix}_{cleanedId}"
            : $"{prefix}_{cleanedId}_{cleanedSuffix}";
    }

    public static DynamicNameSpec BuildDynamicNameEntry(
        string sheetName,
        int startRow,
        int colIndex,
        bool isNumeric,
        string id)
    {
        var colLetter = ColumnIndexToLetter(colIndex);
        var row = Math.Max(1, startRow);
        var quotedSheet = SheetNameEscaper.EscapeSheetName(sheetName);
        var startCell = $"{quotedSheet}!${colLetter}${row}";
        var fullCol = $"{quotedSheet}!${colLetter}${row}:${colLetter}${ExcelMaxRow}";
        var matchToken = isNumeric ? "9E+307" : "REPT(\"z\",255)";
        var formula = $"={startCell}:INDEX({fullCol},MATCH({matchToken},{fullCol}))";

        return new DynamicNameSpec
        {
            DefinedName = BuildSafeDefinedName("_InkCraft_Dyn", id, colLetter),
            RefersToFormula = formula,
            ColumnLetter = colLetter,
            IsNumeric = isNumeric
        };
    }

    public static NaBreakEligibility CheckNaBreakEligibility(int xlChartType, bool is3D)
    {
        if (is3D || !EligibleNaBreakChartTypes.Contains(xlChartType))
        {
            return new NaBreakEligibility
            {
                IsEligible = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Reason = "空值断点仅适用于二维非堆积折线图与 XY 散点图（柱形图、条形图、堆积图或 3D 图表会将 #N/A 绘制为 0）。"
            };
        }

        return new NaBreakEligibility
        {
            IsEligible = true,
            Reason = "符合二维折线图/散点图空值断点规范。"
        };
    }

    public static string BuildNaMirrorFormula(string sourceCellRef, bool convertErrorsToNa)
    {
        var errBranch = convertErrorsToNa ? "NA()" : sourceCellRef;
        return $"=IF(ISERROR({sourceCellRef}),{errBranch},IF(OR(ISBLANK({sourceCellRef}),{sourceCellRef}=\"\"),NA(),{sourceCellRef}))";
    }

    /// <summary>
    /// Excel 2016 perpetual builds (&lt; 16.0.10827) lack the "#N/A as empty cell" toggle and bridge gaps across #N/A.
    /// </summary>
    public static bool NeedsExcel2016NaGapWarning(int hostMajorVersion, int hostBuildNumber)
    {
        if (hostMajorVersion <= 0) return false;
        if (hostMajorVersion < 16) return true;
        return hostMajorVersion == 16 && hostBuildNumber > 0 && hostBuildNumber < 10827;
    }

    public static ControlLinkPlan BuildControlLinkPlan(
        string sourceSheetName,
        GridRect sourceRect,
        IReadOnlyList<string> headers,
        string auxSheetName,
        int auxStartRow,
        int auxStartCol)
    {
        if (sourceRect.Cols < 3 || sourceRect.Rows < 2)
        {
            throw new InvalidOperationException($"[{ErrorCodes.EmptyOrInvalidSelection}] 控件联动至少需要 3 列（1 列分类 + 2 列及以上指标）且包含表头与数据行。");
        }

        var plan = new ControlLinkPlan();
        var metricCount = sourceRect.Cols - 1;
        for (var i = 0; i < metricCount; i++)
        {
            var header = i + 1 < headers.Count && !string.IsNullOrWhiteSpace(headers[i + 1])
                ? headers[i + 1].Trim()
                : $"指标{i + 1}";
            plan.MetricNames.Add(header);
        }
        plan.DefaultMetric = plan.MetricNames[0];

        var srcQuoted = SheetNameEscaper.EscapeSheetName(sourceSheetName);
        var auxQuoted = SheetNameEscaper.EscapeSheetName(auxSheetName);
        var catCol = ColumnIndexToLetter(sourceRect.StartCol);
        var firstMetricCol = ColumnIndexToLetter(sourceRect.StartCol + 1);
        var lastMetricCol = ColumnIndexToLetter(sourceRect.EndCol);

        var headerRow = sourceRect.StartRow;
        var headerRange = $"{srcQuoted}!${firstMetricCol}${headerRow}:${lastMetricCol}${headerRow}";
        plan.ValidationListFormula = $"={headerRange}";

        // Control cell sits at (auxStartRow, auxStartCol + 1) right next to label "当前指标"
        var ctrlCol = ColumnIndexToLetter(auxStartCol + 1);
        plan.ControlCellAddress = $"{auxQuoted}!${ctrlCol}${auxStartRow}";

        var dataRows = sourceRect.Rows - 1;
        for (var r = 0; r < dataRows; r++)
        {
            var srcRow = sourceRect.StartRow + 1 + r;
            plan.RowCategoryFormulas.Add($"={srcQuoted}!{catCol}{srcRow}");
            var rowMetricsRange = $"{srcQuoted}!${firstMetricCol}{srcRow}:${lastMetricCol}{srcRow}";
            plan.RowValueFormulas.Add($"=INDEX({rowMetricsRange},1,MATCH({plan.ControlCellAddress},{headerRange},0))");
        }

        return plan;
    }
}
