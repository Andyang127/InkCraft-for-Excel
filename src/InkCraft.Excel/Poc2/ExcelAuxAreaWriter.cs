using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Poc2;

public sealed class AuxPlacement
{
    public dynamic Sheet { get; set; } = null!;
    public string SheetName { get; set; } = string.Empty;
    public int StartRow { get; set; }
    public int StartCol { get; set; }
    public int Rows { get; set; }
    public int Cols { get; set; }
    public string Address { get; set; } = string.Empty;
}

public static class ExcelAuxAreaWriter
{
    public static int Rgb(int r, int g, int b) => r | (g << 8) | (b << 16);

    public static dynamic GetOrCreateSheet(dynamic wb, string sheetName)
    {
        foreach (dynamic ws in wb.Worksheets)
        {
            if (string.Equals(Convert.ToString(ws.Name), sheetName, StringComparison.OrdinalIgnoreCase))
            {
                return ws;
            }
        }

        dynamic created = wb.Worksheets.Add(After: wb.Worksheets[wb.Worksheets.Count]);
        created.Name = sheetName;
        return created;
    }

    public static dynamic RecreateDemoSheet(dynamic wb, string sheetName)
    {
        foreach (dynamic ws in wb.Worksheets)
        {
            if (string.Equals(Convert.ToString(ws.Name), sheetName, StringComparison.OrdinalIgnoreCase))
            {
                ws.Cells.Clear();
                while (Convert.ToInt32(ws.ChartObjects().Count) > 0)
                {
                    ws.ChartObjects(1).Delete();
                }
                return ws;
            }
        }

        dynamic created = wb.Worksheets.Add(After: wb.Worksheets[wb.Worksheets.Count]);
        created.Name = sheetName;
        return created;
    }

    public static AuxPlacement AllocateAndWrite(
        dynamic sheet,
        int preferredRow,
        int preferredCol,
        object[,] matrix,
        string chartType,
        string refreshMode,
        string id,
        bool shiftDown = false)
    {
        var dataRows = matrix.GetLength(0);
        var dataCols = matrix.GetLength(1);
        var totalRows = dataRows + 1; // +1 for banner row

        var row = Math.Max(1, preferredRow);
        var col = Math.Max(1, preferredCol);
        var placed = false;

        for (var attempt = 0; attempt < 20; attempt++)
        {
            if (IsBlockFree(sheet, row, col, totalRows, dataCols))
            {
                placed = true;
                break;
            }

            if (shiftDown) row += totalRows + 2;
            else col += dataCols + 2;
        }

        if (!placed)
        {
            throw new InvalidOperationException($"[{ErrorCodes.AuxWriteFailed}] 辅助区防覆盖探测超过上限（20 次），请清理空白区域或切换独立辅助表。");
        }

        var bannerRange = sheet.Range[sheet.Cells[row, col], sheet.Cells[row, col + dataCols - 1]];
        sheet.Cells[row, col].Value2 = $"[墨语辅助区 | ID: {id} | {chartType} | {refreshMode} | 请勿手动修改结构]";
        bannerRange.Interior.Color = Rgb(0xF2, 0xF2, 0xF2);
        bannerRange.Font.Name = ExcelChartThemeStyler.PrimaryZhFont;
        bannerRange.Font.Size = 8.5;
        bannerRange.Font.Color = Rgb(0x65, 0x6D, 0x76);

        var dataRange = sheet.Range[sheet.Cells[row + 1, col], sheet.Cells[row + dataRows, col + dataCols - 1]];
        dataRange.Value2 = matrix;
        try
        {
            dataRange.Font.Name = ExcelChartThemeStyler.PrimaryZhFont;
            dataRange.Font.Size = 9.5;
            if (dataRows >= 2 && chartType != "waffle")
            {
                var headerRange = sheet.Range[sheet.Cells[row + 1, col], sheet.Cells[row + 1, col + dataCols - 1]];
                headerRange.Interior.Color = Rgb(0xF6, 0xF8, 0xFA);
                headerRange.Font.Bold = true;
                headerRange.Font.Color = Rgb(0x1F, 0x23, 0x28);
            }
        }
        catch { /* ignore styling errors */ }

        var fullRange = sheet.Range[sheet.Cells[row, col], sheet.Cells[row + dataRows, col + dataCols - 1]];
        return new AuxPlacement
        {
            Sheet = sheet,
            SheetName = Convert.ToString(sheet.Name) ?? string.Empty,
            StartRow = row + 1,
            StartCol = col,
            Rows = dataRows,
            Cols = dataCols,
            Address = Convert.ToString(fullRange.Address) ?? string.Empty
        };
    }

    public static void AttachMetadata(
        dynamic chartObject,
        string id,
        string objectModel,
        string chartType,
        string sourceSheetName,
        string sourceRange,
        AuxPlacement aux,
        string refreshMode,
        List<SeriesRoleEntry> seriesRoles,
        string? groupId = null,
        List<string>? degradedFlags = null)
    {
        var meta = new InkCraftMetadata
        {
            SchemaVersion = 1,
            Id = id,
            ObjectModel = objectModel,
            ChartType = chartType,
            GroupId = groupId,
            SourceSheet = new SheetIdentity { Name = sourceSheetName },
            SourceRange = sourceRange,
            AuxMode = aux.SheetName == "_InkCraft_Data" ? "dedicatedSheet" : "sameSheetRight",
            AuxSheet = new SheetIdentity { Name = aux.SheetName },
            AuxRange = aux.Address,
            RefreshMode = refreshMode,
            SeriesRoles = seriesRoles,
            DegradedFlags = degradedFlags ?? new List<string>()
        };

        var existingAlt = string.Empty;
        try { existingAlt = Convert.ToString(chartObject.ShapeRange.AlternativeText) ?? string.Empty; } catch { /* ignore */ }
        chartObject.ShapeRange.AlternativeText = MetadataEnvelope.AppendOrReplace(existingAlt, meta);
    }

    private static bool IsBlockFree(dynamic sheet, int row, int col, int rows, int cols)
    {
        const int maxExcelRows = 1048576;
        const int maxExcelCols = 16384;
        var r1 = Math.Max(1, row - 1);
        var c1 = Math.Max(1, col - 1);
        var r2 = row + rows;
        var c2 = col + cols;
        if (r2 > maxExcelRows || c2 > maxExcelCols) return false;

        dynamic probe = sheet.Range[sheet.Cells[r1, c1], sheet.Cells[r2, c2]];

        try
        {
            var merged = probe.MergeCells;
            if (merged is bool mb && mb) return false;
            if (merged == null || merged is DBNull) return false;
        }
        catch
        {
            return false; // fail safe when MergeCells check fails
        }

        try
        {
            var hasFormula = probe.HasFormula;
            if (hasFormula is bool hf && hf) return false;
            if (hasFormula == null || hasFormula is DBNull) return false;
        }
        catch
        {
            return false;
        }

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
                if (r1 <= loR2 && r2 >= loR1 && c1 <= loC2 && c2 >= loC1)
                {
                    return false;
                }
            }
        }
        catch
        {
            // ignore only if worksheet does not expose ListObjects
        }

        var raw = probe.Value2;
        if (raw is object[,] arr)
        {
            for (var r = arr.GetLowerBound(0); r <= arr.GetUpperBound(0); r++)
            {
                for (var c = arr.GetLowerBound(1); c <= arr.GetUpperBound(1); c++)
                {
                    if (arr[r, c] != null && !string.IsNullOrEmpty(Convert.ToString(arr[r, c])))
                    {
                        return false;
                    }
                }
            }
            return true;
        }

        return raw == null || string.IsNullOrEmpty(Convert.ToString(raw));
    }
}
