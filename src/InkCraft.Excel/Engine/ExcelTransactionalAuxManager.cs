using System;
using System.Text.RegularExpressions;
using InkCraft.Core.Data;
using InkCraft.Core.Host;
using InkCraft.Core.Layout;
using InkCraft.Excel.Poc2;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Engine;

public sealed class ExcelAuxTransaction
{
    public AuxPlacement Placement { get; set; } = null!;
    public AuxResizeDecision Decision { get; set; } = null!;
    public Action FinalizeAfterRebind { get; set; } = () => { };
    public Action RollbackOnRebindError { get; set; } = () => { };
}

public static class ExcelTransactionalAuxManager
{
    private static readonly Regex A1RectRegex = new(@"^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$", RegexOptions.Compiled | RegexOptions.IgnoreCase);

    public static GridRect? ParseA1Rect(string? address)
    {
        if (string.IsNullOrWhiteSpace(address)) return null;
        var clean = address!;
        var bang = clean.LastIndexOf('!');
        if (bang >= 0) clean = clean.Substring(bang + 1);
        clean = clean.Trim();
        var m = A1RectRegex.Match(clean);
        if (!m.Success) return null;

        var c1 = ColLetterToIndex(m.Groups[1].Value);
        var r1 = int.Parse(m.Groups[2].Value);
        var c2 = m.Groups[3].Success ? ColLetterToIndex(m.Groups[3].Value) : c1;
        var r2 = m.Groups[4].Success ? int.Parse(m.Groups[4].Value) : r1;

        return new GridRect(Math.Min(r1, r2), Math.Min(c1, c2), Math.Abs(r2 - r1) + 1, Math.Abs(c2 - c1) + 1);
    }

    public static string FormatA1Rect(GridRect rect)
    {
        var c1 = ColIndexToLetter(rect.StartCol);
        var c2 = ColIndexToLetter(rect.StartCol + rect.Cols - 1);
        return $"${c1}${rect.StartRow}:${c2}${rect.StartRow + rect.Rows - 1}";
    }

    public static int ColLetterToIndex(string letters)
    {
        var n = 0;
        foreach (var ch in letters.ToUpperInvariant())
        {
            n = n * 26 + (ch - 'A' + 1);
        }
        return n;
    }

    public static string ColIndexToLetter(int col)
    {
        var s = string.Empty;
        var n = col;
        while (n > 0)
        {
            n--;
            s = (char)('A' + (n % 26)) + s;
            n /= 26;
        }
        return s;
    }

    public static ExcelAuxTransaction PrepareUpdate(
        dynamic wb,
        dynamic currentSheet,
        GridRect currentFullAuxRect,
        object[,] matrix,
        string chartType,
        string refreshMode,
        string id)
    {
        var newTotalRows = matrix.GetLength(0) + 1;
        var newCols = matrix.GetLength(1);

        var decision = AuxResizePlanner.Plan(
            currentFullAuxRect,
            newTotalRows,
            newCols,
            rect => IsRectFree(currentSheet, rect),
            allowDedicatedSheetFallback: true);

        if (decision.Action == AuxResizeAction.FailInsufficientSpace)
        {
            throw new InvalidOperationException($"[{ErrorCodes.AuxWriteFailed}] 辅助区扩展空间不足，且无法迁移。");
        }

        if (decision.Action == AuxResizeAction.MigrateDedicatedSheet)
        {
            dynamic dataSheet = ExcelAuxAreaWriter.GetOrCreateSheet(wb, "_InkCraft_Data");
            var placement = ExcelAuxAreaWriter.AllocateAndWrite(dataSheet, 1, 1, matrix, chartType, refreshMode, id, shiftDown: true);
            var writtenRect = ParseA1Rect(placement.Address);
            return new ExcelAuxTransaction
            {
                Placement = placement,
                Decision = decision,
                FinalizeAfterRebind = () =>
                {
                    if (decision.OldClearRect.HasValue) ClearRect(currentSheet, decision.OldClearRect.Value);
                },
                RollbackOnRebindError = () =>
                {
                    if (writtenRect.HasValue) ClearRect(dataSheet, writtenRect.Value);
                }
            };
        }

        // Snapshot original block before in-place overwrite so RollbackOnRebindError can restore cleanly
        object? originalSnapshot = null;
        if (decision.Action == AuxResizeAction.InPlace ||
            decision.Action == AuxResizeAction.GrowInPlace ||
            decision.Action == AuxResizeAction.ShrinkAndClearTail)
        {
            try
            {
                originalSnapshot = currentSheet.Range[
                    currentSheet.Cells[currentFullAuxRect.StartRow, currentFullAuxRect.StartCol],
                    currentSheet.Cells[currentFullAuxRect.EndRow, currentFullAuxRect.EndCol]].Value2;
            }
            catch { /* ignore */ }
        }

        var written = WriteAuxBlockAt(currentSheet, decision.TargetRect, matrix, chartType, refreshMode, id);
        return new ExcelAuxTransaction
        {
            Placement = written,
            Decision = decision,
            FinalizeAfterRebind = () =>
            {
                if (decision.TailClearRect.HasValue) ClearRect(currentSheet, decision.TailClearRect.Value);
                if (decision.TailColClearRect.HasValue) ClearRect(currentSheet, decision.TailColClearRect.Value);
                if (decision.OldClearRect.HasValue) ClearRect(currentSheet, decision.OldClearRect.Value);
            },
            RollbackOnRebindError = () =>
            {
                if (decision.Action == AuxResizeAction.RelocateSameSheet)
                {
                    ClearRect(currentSheet, decision.TargetRect);
                }
                else if (originalSnapshot != null)
                {
                    try
                    {
                        if (decision.Action == AuxResizeAction.GrowInPlace) ClearRect(currentSheet, decision.TargetRect);
                        currentSheet.Range[
                            currentSheet.Cells[currentFullAuxRect.StartRow, currentFullAuxRect.StartCol],
                            currentSheet.Cells[currentFullAuxRect.EndRow, currentFullAuxRect.EndCol]].Value2 = originalSnapshot;
                    }
                    catch { /* ignore */ }
                }
            }
        };
    }

    private static bool IsRectFree(dynamic sheet, GridRect rect)
    {
        var r2 = rect.StartRow + rect.Rows - 1;
        var c2 = rect.StartCol + rect.Cols - 1;
        if (r2 > 1048576 || c2 > 16384) return false;

        dynamic probe = sheet.Range[sheet.Cells[rect.StartRow, rect.StartCol], sheet.Cells[r2, c2]];
        try
        {
            var merged = probe.MergeCells;
            if (merged is bool mb && mb) return false;
            if (merged == null || merged is DBNull) return false;
        }
        catch { return false; }

        try
        {
            var hf = probe.HasFormula;
            if (hf is bool b && b) return false;
            if (hf == null || hf is DBNull) return false;
        }
        catch { return false; }

        try
        {
            var loCount = Convert.ToInt32(sheet.ListObjects.Count);
            for (var i = 1; i <= loCount; i++)
            {
                dynamic loRange = sheet.ListObjects[i].Range;
                var loR1 = Convert.ToInt32(loRange.Row);
                var loC1 = Convert.ToInt32(loRange.Column);
                var loR2 = loR1 + Convert.ToInt32(loRange.Rows.Count) - 1;
                var loC2 = loC1 + Convert.ToInt32(loRange.Columns.Count) - 1;
                if (rect.StartRow <= loR2 && r2 >= loR1 && rect.StartCol <= loC2 && c2 >= loC1) return false;
            }
        }
        catch { /* ignore */ }

        var raw = probe.Value2;
        if (raw is object[,] arr)
        {
            for (var r = arr.GetLowerBound(0); r <= arr.GetUpperBound(0); r++)
            {
                for (var c = arr.GetLowerBound(1); c <= arr.GetUpperBound(1); c++)
                {
                    if (arr[r, c] != null && !string.IsNullOrEmpty(Convert.ToString(arr[r, c]))) return false;
                }
            }
            return true;
        }

        return raw == null || string.IsNullOrEmpty(Convert.ToString(raw));
    }

    private static void ClearRect(dynamic sheet, GridRect rect)
    {
        try
        {
            sheet.Range[sheet.Cells[rect.StartRow, rect.StartCol], sheet.Cells[rect.StartRow + rect.Rows - 1, rect.StartCol + rect.Cols - 1]].Clear();
        }
        catch { /* ignore */ }
    }

    private static AuxPlacement WriteAuxBlockAt(
        dynamic sheet,
        GridRect target,
        object[,] matrix,
        string chartType,
        string refreshMode,
        string id)
    {
        var dataRows = matrix.GetLength(0);
        var dataCols = matrix.GetLength(1);
        dynamic bannerRange = sheet.Range[sheet.Cells[target.StartRow, target.StartCol], sheet.Cells[target.StartRow, target.StartCol + dataCols - 1]];
        sheet.Cells[target.StartRow, target.StartCol].Value2 = $"[墨语辅助区 | ID: {id} | {chartType} | {refreshMode} | 请勿手动修改结构]";
        try
        {
            bannerRange.Interior.Color = ExcelAuxAreaWriter.Rgb(0xF2, 0xF2, 0xF2);
            bannerRange.Font.Name = ExcelChartThemeStyler.PrimaryZhFont;
            bannerRange.Font.Size = 8.5;
            bannerRange.Font.Color = ExcelAuxAreaWriter.Rgb(0x65, 0x6D, 0x76);
        }
        catch { /* ignore */ }

        dynamic dataRange = sheet.Range[sheet.Cells[target.StartRow + 1, target.StartCol], sheet.Cells[target.StartRow + dataRows, target.StartCol + dataCols - 1]];
        dataRange.Value2 = matrix;
        try
        {
            dataRange.Font.Name = ExcelChartThemeStyler.PrimaryZhFont;
            dataRange.Font.Size = 9.5;
            if (dataRows >= 2)
            {
                dynamic headerRange = sheet.Range[sheet.Cells[target.StartRow + 1, target.StartCol], sheet.Cells[target.StartRow + 1, target.StartCol + dataCols - 1]];
                headerRange.Interior.Color = ExcelAuxAreaWriter.Rgb(0xF6, 0xF8, 0xFA);
                headerRange.Font.Bold = true;
            }
        }
        catch { /* ignore */ }

        dynamic fullRange = sheet.Range[sheet.Cells[target.StartRow, target.StartCol], sheet.Cells[target.StartRow + dataRows, target.StartCol + dataCols - 1]];
        return new AuxPlacement
        {
            Sheet = sheet,
            SheetName = Convert.ToString(sheet.Name) ?? string.Empty,
            StartRow = target.StartRow + 1,
            StartCol = target.StartCol,
            Rows = dataRows,
            Cols = dataCols,
            Address = Convert.ToString(fullRange.Address) ?? FormatA1Rect(target)
        };
    }
}
