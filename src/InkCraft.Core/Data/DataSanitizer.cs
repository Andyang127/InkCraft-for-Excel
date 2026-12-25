using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using InkCraft.Core.Charts;
using InkCraft.Core.Host;

namespace InkCraft.Core.Data;

public sealed class SanitizeOptions
{
    public bool HasHeader { get; set; } = true;
    public int[] NumericColumns { get; set; } = Array.Empty<int>();
    public int MinCleanRows { get; set; } = 2;
    public bool[]? HiddenRows { get; set; }
}

public sealed class SanitizedTableResult
{
    public bool Success { get; set; }
    public string? ErrorCode { get; set; }
    public string? ErrorMessage { get; set; }
    public List<string> Headers { get; } = new();
    public List<object?[]> CleanRows { get; } = new();
    public List<int> DroppedRowIndices { get; } = new();
    public int ErrorCellCount { get; set; }
    public int TextInNumericCount { get; set; }
    public int HiddenSkippedCount { get; set; }
    public string Fingerprint { get; set; } = string.Empty;
    public List<ChartWarning> Warnings { get; } = new();
}

public static class DataSanitizer
{
    private static readonly HashSet<string> ExcelErrorTokens = new(StringComparer.OrdinalIgnoreCase)
    {
        "#N/A", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!", "#GETTING_DATA"
    };

    public static bool IsExcelError(object? cell)
    {
        if (cell == null || cell is DBNull) return false;
        // Excel COM returns CVErr boxed as Int32 (e.g. -2146826246 for #N/A)
        if (cell is int errCode && errCode <= -2146826200) return true;
        var s = Convert.ToString(cell, CultureInfo.InvariantCulture)?.Trim();
        return !string.IsNullOrEmpty(s) && ExcelErrorTokens.Contains(s!);
    }

    public static bool IsBlank(object? cell)
    {
        if (cell == null || cell is DBNull) return true;
        if (cell is string s) return string.IsNullOrWhiteSpace(s);
        return false;
    }

    private static readonly System.Text.RegularExpressions.Regex ValidNumberRegex =
        new(@"^[+-]?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?([eE][+-]?\d+)?$", System.Text.RegularExpressions.RegexOptions.Compiled);

    public static bool TryParseFiniteNumber(object? cell, out double value)
    {
        value = double.NaN;
        if (cell == null || cell is DBNull || IsExcelError(cell)) return false;
        if (cell is double d)
        {
            if (double.IsNaN(d) || double.IsInfinity(d)) return false;
            value = d == 0.0 ? 0.0 : d;
            return true;
        }
        if (cell is float f)
        {
            if (float.IsNaN(f) || float.IsInfinity(f)) return false;
            value = f == 0.0f ? 0.0 : f;
            return true;
        }
        if (cell is int i) { value = i; return true; }
        if (cell is long l) { value = l; return true; }
        if (cell is decimal m) { value = (double)m; return true; }

        var s = Convert.ToString(cell, CultureInfo.InvariantCulture)?.Trim();
        if (string.IsNullOrEmpty(s) || !ValidNumberRegex.IsMatch(s!)) return false;
        var clean = s!.Replace(",", string.Empty);
        if (double.TryParse(clean, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed)
            && !double.IsNaN(parsed) && !double.IsInfinity(parsed))
        {
            value = parsed == 0.0 ? 0.0 : parsed;
            return true;
        }
        return false;
    }

    public static string FormatCanonicalNumber(double num)
    {
        if (num == 0.0) return "0";
        return num.ToString("0.############E+0", CultureInfo.InvariantCulture);
    }

    public static SanitizedTableResult Sanitize(object?[,]? rawGrid, SanitizeOptions? options = null)
    {
        options ??= new SanitizeOptions();
        var result = new SanitizedTableResult();
        if (rawGrid == null || rawGrid.GetLength(0) == 0 || rawGrid.GetLength(1) == 0)
        {
            result.Success = false;
            result.ErrorCode = ErrorCodes.EmptyOrInvalidSelection;
            result.ErrorMessage = "选区为空，无法解析有效数据。";
            return result;
        }

        var rowOffset = rawGrid.GetLowerBound(0);
        var colOffset = rawGrid.GetLowerBound(1);
        var totalRows = rawGrid.GetLength(0);
        var totalCols = rawGrid.GetLength(1);

        // Trim completely blank trailing rows without warning
        var effectiveRows = totalRows;
        while (effectiveRows > 0 && IsRowCompletelyBlank(rawGrid, rowOffset + effectiveRows - 1, colOffset, totalCols))
        {
            effectiveRows--;
        }

        if (effectiveRows == 0)
        {
            result.Success = false;
            result.ErrorCode = ErrorCodes.EmptyOrInvalidSelection;
            result.ErrorMessage = "选区内全部为空单元格。";
            return result;
        }

        var dataStartRow = 0;
        if (options.HasHeader)
        {
            for (var c = 0; c < totalCols; c++)
            {
                var h = rawGrid[rowOffset, colOffset + c];
                var text = IsBlank(h) ? $"列{c + 1}" : Convert.ToString(h, CultureInfo.InvariantCulture)!.Trim();
                result.Headers.Add(text);
            }
            dataStartRow = 1;
        }
        else
        {
            for (var c = 0; c < totalCols; c++) result.Headers.Add($"列{c + 1}");
        }

        var numericSet = new HashSet<int>(options.NumericColumns ?? Array.Empty<int>());
        var midBlankDropped = 0;

        for (var r = dataStartRow; r < effectiveRows; r++)
        {
            if (options.HiddenRows != null && r < options.HiddenRows.Length && options.HiddenRows[r])
            {
                result.HiddenSkippedCount++;
                result.DroppedRowIndices.Add(r);
                continue;
            }

            if (IsRowCompletelyBlank(rawGrid, rowOffset + r, colOffset, totalCols))
            {
                midBlankDropped++;
                result.DroppedRowIndices.Add(r);
                continue;
            }

            var cleanRow = new object?[totalCols];
            var rowDirty = false;
            for (var c = 0; c < totalCols; c++)
            {
                var cell = rawGrid[rowOffset + r, colOffset + c];
                if (IsExcelError(cell))
                {
                    result.ErrorCellCount++;
                    rowDirty = true;
                    continue;
                }

                if (numericSet.Contains(c))
                {
                    if (TryParseFiniteNumber(cell, out var num))
                    {
                        cleanRow[c] = num;
                    }
                    else
                    {
                        if (!IsBlank(cell)) result.TextInNumericCount++;
                        rowDirty = true;
                    }
                }
                else
                {
                    cleanRow[c] = IsBlank(cell) ? string.Empty : Convert.ToString(cell, CultureInfo.InvariantCulture)!.Trim();
                }
            }

            if (rowDirty)
            {
                result.DroppedRowIndices.Add(r);
            }
            else
            {
                result.CleanRows.Add(cleanRow);
            }
        }

        if (midBlankDropped > 0 || result.ErrorCellCount > 0 || result.TextInNumericCount > 0 || result.HiddenSkippedCount > 0)
        {
            result.Warnings.Add(new ChartWarning
            {
                Code = ErrorCodes.BoundaryDegradationWarning,
                Message = $"数据体检已过滤异常行：中间空行 {midBlankDropped}、公式错误 {result.ErrorCellCount}、非数值文本 {result.TextInNumericCount}、隐藏行 {result.HiddenSkippedCount}。"
            });
        }

        result.Fingerprint = ComputeFingerprint(rawGrid, effectiveRows);

        if (result.CleanRows.Count < options.MinCleanRows)
        {
            result.Success = false;
            result.ErrorCode = ErrorCodes.InsufficientSampleOrStat;
            result.ErrorMessage = $"清洗后有效数据仅 {result.CleanRows.Count} 行，少于最低要求（{options.MinCleanRows} 行）。";
            return result;
        }

        result.Success = true;
        return result;
    }

    public static string ComputeFingerprint(object?[,] rawGrid, int? maxRows = null)
    {
        var rowOffset = rawGrid.GetLowerBound(0);
        var colOffset = rawGrid.GetLowerBound(1);
        var rows = Math.Min(rawGrid.GetLength(0), maxRows ?? rawGrid.GetLength(0));
        var cols = rawGrid.GetLength(1);

        var sb = new StringBuilder(rows * cols * 8);
        sb.Append(rows).Append('x').Append(cols).Append('\n');
        for (var r = 0; r < rows; r++)
        {
            for (var c = 0; c < cols; c++)
            {
                if (c > 0) sb.Append('\t');
                var cell = rawGrid[rowOffset + r, colOffset + c];
                if (IsBlank(cell)) continue;
                if (TryParseFiniteNumber(cell, out var num))
                {
                    sb.Append(FormatCanonicalNumber(num));
                }
                else
                {
                    sb.Append(Convert.ToString(cell, CultureInfo.InvariantCulture)?.Trim());
                }
            }
            sb.Append('\n');
        }

        var bytes = Encoding.UTF8.GetBytes(sb.ToString());
        ulong hash = 14695981039346656037UL;
        const ulong prime = 1099511628211UL;
        for (var i = 0; i < bytes.Length; i++)
        {
            hash ^= bytes[i];
            hash *= prime;
        }
        return hash.ToString("x16", CultureInfo.InvariantCulture);
    }

    private static bool IsRowCompletelyBlank(object?[,] grid, int r, int colOffset, int cols)
    {
        for (var c = 0; c < cols; c++)
        {
            if (!IsBlank(grid[r, colOffset + c])) return false;
        }
        return true;
    }
}
