using System;
using System.Collections.Generic;
using InkCraft.Core.Data;
using InkCraft.Core.Dynamic;
using InkCraft.Core.Formula;
using InkCraft.Core.Host;
using InkCraft.Core.Layout;
using InkCraft.Core.Metadata;
using InkCraft.Core.Styling;
using InkCraft.Excel.Engine;
using InkCraft.Excel.Poc2;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Dynamic;

/// <summary>
/// Excel COM implementation of M3「动态交互」4 tools:
/// 绑定超表 (ListObject), 动态名称 (non-volatile INDEX+MATCH), 控件联动 (DataValidation + INDEX+MATCH), 空值断点 (non-destructive NA() mirror).
/// </summary>
public static class ExcelDynamicInteractionService
{
    private const int XlSrcRange = 1;
    private const int XlYes = 1;
    private const int XlValidateList = 3;
    private const int XlValidAlertStop = 1;
    private const int XlBetween = 1;
    private const int XlColumnClustered = 51;
    private const int XlColumns = 2;
    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlPrimary = 1;
    private const int XlNotPlotted = 1;

    public static EngineActionResult BindTable(dynamic wb, dynamic sheet, dynamic? selectionRange, dynamic? activeChartObj = null)
    {
        if (IsSheetProtected((object)sheet))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.WorksheetProtected, Message = "当前工作表处于保护状态，无法创建超级表。" };
        }

        dynamic? targetRange = ResolveTargetRange((object)wb, (object)sheet, selectionRange, activeChartObj, out GridRect? srcRect);
        if (targetRange is null || !srcRect.HasValue || srcRect.Value.Rows < 2 || srcRect.Value.Cols < 2)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.EmptyOrInvalidSelection, Message = "请先选中至少 2 行 × 2 列的连续数据区域（含表头），或选中墨语受控图表。" };
        }

        if (HasMergedCells((object)targetRange!))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.MergedCellsNotSupported, Message = "选区包含合并单元格，无法转换为超级表，请取消合并后重试。" };
        }

        var existing = ExcelListObjectResolver.TryResolve((object)sheet, srcRect.Value.StartRow, srcRect.Value.StartCol);
        if (existing != null)
        {
            return new EngineActionResult
            {
                Success = true,
                Message = $"当前区域已属于超级表「{existing.TableName}」（{existing.Rows} 行 × {existing.Cols} 列），已直接复用，新增行时墨语图表将自动扩展联动。"
            };
        }

        try
        {
            dynamic lo = sheet.ListObjects.Add(XlSrcRange, targetRange, Type.Missing, XlYes);
            var tableName = DynamicInteractionRules.BuildTableName(DateTime.Now.ToString("HHmmss"));
            try { lo.Name = tableName; } catch { /* keep Excel default TableN if name collides */ }
            var finalName = Convert.ToString(lo.Name) ?? tableName;

            var rebound = false;
            if (activeChartObj != null)
            {
                try
                {
                    activeChartObj.Chart.SetSourceData(lo.Range);
                    rebound = true;
                }
                catch { /* preserve original chart if rebind unsupported */ }
            }

            return new EngineActionResult
            {
                Success = true,
                Message = rebound
                    ? $"已将图表源数据转换为超级表「{finalName}」（{srcRect.Value.Rows} 行 × {srcRect.Value.Cols} 列）并自动重绑图表数据源。"
                    : $"已成功将数据区转换为超级表「{finalName}」（{srcRect.Value.Rows} 行 × {srcRect.Value.Cols} 列），后续在底部追加数据将自动纳入图表范围。"
            };
        }
        catch (Exception ex)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.AuxWriteFailed, Message = $"转换超级表失败：{ex.Message}" };
        }
    }

    public static EngineActionResult CreateDynamicNames(dynamic wb, dynamic sheet, dynamic? selectionRange)
    {
        if (IsSheetProtected((object)sheet))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.WorksheetProtected, Message = "当前工作表处于保护状态，无法写入动态名称。" };
        }

        dynamic? targetRange = ResolveTargetRange((object)wb, (object)sheet, selectionRange, null, out GridRect? srcRect);
        if (targetRange is null || !srcRect.HasValue || srcRect.Value.Rows < 2 || srcRect.Value.Cols < 1)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.EmptyOrInvalidSelection, Message = "请先选中包含表头与数据的连续区域。" };
        }

        if (HasMergedCells((object)targetRange!))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.MergedCellsNotSupported, Message = "选区包含合并单元格，请取消合并后重试。" };
        }

        var rect = srcRect.Value;
        var rawGrid = Normalize2D((object?)targetRange.Value2);
        var sheetName = Convert.ToString(sheet.Name) ?? "Sheet1";
        var id = DateTime.Now.ToString("HHmmss");
        var created = new List<dynamic>();
        var createdNames = new List<string>();

        try
        {
            for (var c = 0; c < rect.Cols; c++)
            {
                var isNumeric = DetectNumericColumn(rawGrid, c, startRowOffset: 1);
                var spec = DynamicInteractionRules.BuildDynamicNameEntry(
                    sheetName,
                    rect.StartRow + 1,
                    rect.StartCol + c,
                    isNumeric,
                    id);
                dynamic nameObj = sheet.Names.Add(Name: spec.DefinedName, RefersTo: spec.RefersToFormula);
                created.Add(nameObj);
                createdNames.Add(spec.DefinedName);
            }

            return new EngineActionResult
            {
                Success = true,
                Message = $"已创建 {createdNames.Count} 个非易失 INDEX+MATCH 动态名称：{string.Join("、", createdNames)}（新增行自动扩展，不含易失 OFFSET）。"
            };
        }
        catch (Exception ex)
        {
            foreach (var n in created)
            {
                try { n.Delete(); } catch { /* ignore rollback */ }
            }
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.AuxWriteFailed, Message = $"创建动态名称失败并已回滚：{ex.Message}" };
        }
    }

    public static EngineActionResult CreateControlLinkedChart(
        dynamic wb,
        dynamic sheet,
        dynamic? selectionRange,
        string themeId = "fluent_modern",
        string canvasPreset = "standard_report",
        string auxMode = "sameSheetRight",
        dynamic? activeChartObj = null)
    {
        if (IsSheetProtected((object)sheet))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.WorksheetProtected, Message = "当前工作表处于保护状态，无法创建控件联动图表。" };
        }

        dynamic? targetRange = ResolveTargetRange((object)wb, (object)sheet, selectionRange, activeChartObj, out GridRect? srcRect);
        if (targetRange is null || !srcRect.HasValue || srcRect.Value.Cols < 3 || srcRect.Value.Rows < 2)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.EmptyOrInvalidSelection, Message = "控件联动至少需要 3 列（1 列分类 + 2 列及以上指标）且包含表头与数据行。" };
        }

        if (HasMergedCells((object)targetRange!))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.MergedCellsNotSupported, Message = "选区包含合并单元格，请取消合并后重试。" };
        }

        var rect = srcRect.Value;
        var rawGrid = Normalize2D((object?)targetRange.Value2);
        var headers = ExtractRowStrings(rawGrid, 0, rect.Cols);
        var sheetName = Convert.ToString(sheet.Name) ?? "Sheet1";
        var id = $"IC_CTRL_{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}";

        // Place control cell on current sheet right blank area so user can switch dropdown right beside the chart
        var useDedicated = string.Equals(auxMode, "dedicatedSheet", StringComparison.OrdinalIgnoreCase);
        dynamic auxSheet = useDedicated ? ExcelAuxAreaWriter.GetOrCreateSheet(wb, "_InkCraft_Data") : sheet;
        var preferredCol = useDedicated ? 1 : rect.StartCol + rect.Cols + 2;

        var dataRows = rect.Rows - 1;
        var placeholder = new object[dataRows + 2, 2];
        placeholder[0, 0] = "切换指标";
        placeholder[0, 1] = headers.Count > 1 ? headers[1] : "指标1";
        placeholder[1, 0] = headers.Count > 0 ? headers[0] : "类别";
        placeholder[1, 1] = placeholder[0, 1];
        for (var r = 0; r < dataRows; r++)
        {
            placeholder[r + 2, 0] = rawGrid[rawGrid.GetLowerBound(0) + 1 + r, rawGrid.GetLowerBound(1)] ?? string.Empty;
            placeholder[r + 2, 1] = rawGrid[rawGrid.GetLowerBound(0) + 1 + r, rawGrid.GetLowerBound(1) + 1] ?? 0;
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(
            auxSheet,
            1,
            preferredCol,
            placeholder,
            "control_link",
            "实时公式",
            id,
            shiftDown: useDedicated);

        var plan = DynamicInteractionRules.BuildControlLinkPlan(
            sheetName,
            rect,
            headers,
            aux.SheetName,
            aux.StartRow,
            aux.StartCol);

        // Attach native Data Validation dropdown on control cell (universal across Excel 2016-365 & WPS)
        dynamic ctrlCell = auxSheet.Cells[aux.StartRow, aux.StartCol + 1];
        ctrlCell.Value2 = plan.DefaultMetric;
        try
        {
            ctrlCell.Validation.Delete();
            ctrlCell.Validation.Add(XlValidateList, XlValidAlertStop, XlBetween, plan.ValidationListFormula);
            ctrlCell.Interior.Color = ExcelAuxAreaWriter.Rgb(0xED, 0xF5, 0xFC);
            ctrlCell.Font.Bold = true;
            ctrlCell.Font.Color = ExcelAuxAreaWriter.Rgb(0x15, 0x65, 0xB0);
        }
        catch { /* ignore validation styling issues */ }

        // Live header + INDEX+MATCH data rows
        auxSheet.Cells[aux.StartRow + 1, aux.StartCol + 1].Formula = $"={plan.ControlCellAddress}";
        var formulas = new object[dataRows, 2];
        for (var r = 0; r < dataRows; r++)
        {
            formulas[r, 0] = plan.RowCategoryFormulas[r];
            formulas[r, 1] = plan.RowValueFormulas[r];
        }
        auxSheet.Range[
            auxSheet.Cells[aux.StartRow + 2, aux.StartCol],
            auxSheet.Cells[aux.StartRow + 1 + dataRows, aux.StartCol + 1]].Formula = formulas;

        dynamic dataRng = auxSheet.Range[
            auxSheet.Cells[aux.StartRow + 1, aux.StartCol],
            auxSheet.Cells[aux.StartRow + 1 + dataRows, aux.StartCol + 1]];

        if (activeChartObj != null)
        {
            // Second entry (§5.5): bind dropdown proxy directly onto existing selected chart
            try
            {
                activeChartObj.Chart.SetSourceData(dataRng, XlColumns);
                return new EngineActionResult
                {
                    Success = true,
                    Message = $"已为当前选中图表追加「控件联动」（支持 {plan.MetricNames.Count} 项指标切换）。点击单元格 {plan.ControlCellAddress} 右侧下拉箭头即可实时切换指标。"
                };
            }
            catch { /* fall through to create a fresh linked chart safely */ }
        }

        // Bind clean Fluent chart
        var occupied = CollectOccupiedRects(sheet);
        var slot = CanvasLayoutEngine.FindSlot(new CanvasRect(Math.Max(340.0, GetUsedRangeRightPt(sheet) + 18.0), 16, 480, 300), occupied, canvasPreset);
        dynamic chartObj = sheet.ChartObjects().Add(slot.LeftPt, slot.TopPt, slot.WidthPt, slot.HeightPt);
        dynamic ch = chartObj.Chart;
        var theme = ThemeRegistry.GetTheme(themeId);

        ch.ChartType = XlColumnClustered;
        ch.SetSourceData(dataRng, XlColumns);
        ExcelChartThemeStyler.ApplyBaseStyle(ch, "指标动态联动对比（下拉切换）", 13.5f, showLegend: false);
        ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
        ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
        try
        {
            ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = theme.SeriesRgb[0];
            ExcelChartThemeStyler.StyleDataLabels(ch.SeriesCollection(1), position: 2);
        }
        catch { /* ignore */ }

        ExcelAuxAreaWriter.AttachMetadata(
            chartObj,
            id,
            "Chart",
            "control_link",
            sheetName,
            ExcelTransactionalAuxManager.FormatA1Rect(rect),
            aux,
            "liveFormula",
            new List<SeriesRoleEntry> { new() { Index = 1, Role = "primary" } });

        return new EngineActionResult
        {
            Success = true,
            Message = $"已生成「控件联动」图表（支持 {plan.MetricNames.Count} 项指标切换）。点击单元格 {plan.ControlCellAddress} 右侧下拉箭头即可实时切换展示指标。"
        };
    }

    public static EngineActionResult ApplyNaBreakMirror(
        dynamic wb,
        dynamic sheet,
        dynamic? selectionRange,
        dynamic? activeChartObj,
        bool convertErrorsToNa,
        int hostMajorVersion = 16,
        int hostBuildNumber = 0,
        bool rebindActiveChart = false)
    {
        if (IsSheetProtected((object)sheet))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.WorksheetProtected, Message = "当前工作表处于保护状态，无法生成空值断点镜像列。" };
        }

        if (activeChartObj != null)
        {
            var chartType = 0;
            var is3D = false;
            try
            {
                chartType = Convert.ToInt32(activeChartObj.Chart.ChartType);
                is3D = chartType is -4101 or -4100 or -4102 or 54 or 55 or 56 or 60 or 61 or 62;
            }
            catch { /* ignore */ }

            var elig = DynamicInteractionRules.CheckNaBreakEligibility(chartType, is3D);
            if (!elig.IsEligible)
            {
                return new EngineActionResult { Success = false, ErrorCode = elig.ErrorCode, Message = elig.Reason };
            }
        }

        dynamic? targetRange = ResolveTargetRange((object)wb, (object)sheet, selectionRange, activeChartObj, out GridRect? srcRect);
        if (targetRange is null || !srcRect.HasValue || srcRect.Value.Rows < 2)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.EmptyOrInvalidSelection, Message = "请先选中待防跌零处理的数据列（至少 2 行），或选中包含墨语元数据的二维折线/散点图。" };
        }

        if (HasMergedCells((object)targetRange!))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.MergedCellsNotSupported, Message = "选区包含合并单元格，请取消合并后重试。" };
        }

        var rect = srcRect.Value;
        var sheetName = Convert.ToString(sheet.Name) ?? "Sheet1";
        var srcQuoted = SheetNameEscaper.EscapeSheetName(sheetName);
        var id = DateTime.Now.ToString("HHmmss");
        var mirrorRows = rect.Rows;
        var mirrorCols = rect.Cols;
        var seed = new object[mirrorRows, mirrorCols];
        var rawGrid = Normalize2D((object?)targetRange.Value2);
        for (var c = 0; c < mirrorCols; c++)
        {
            var h = c < rawGrid.GetLength(1) ? Convert.ToString(rawGrid[rawGrid.GetLowerBound(0), rawGrid.GetLowerBound(1) + c]) : $"列{c + 1}";
            seed[0, c] = $"{(string.IsNullOrWhiteSpace(h) ? $"列{c + 1}" : h)}_断点镜像";
        }

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(
            sheet,
            rect.StartRow > 1 ? rect.StartRow - 1 : 1,
            rect.StartCol + rect.Cols + 2,
            seed,
            $"_InkCraft_Mirror_{id}",
            "实时公式",
            id,
            shiftDown: false);

        var formulaMatrix = new object[mirrorRows - 1, mirrorCols];
        for (var r = 1; r < mirrorRows; r++)
        {
            for (var c = 0; c < mirrorCols; c++)
            {
                var colLetter = DynamicInteractionRules.ColumnIndexToLetter(rect.StartCol + c);
                var cellRef = $"{srcQuoted}!{colLetter}{rect.StartRow + r}";
                formulaMatrix[r - 1, c] = c == 0 && mirrorCols >= 2
                    ? $"={cellRef}"
                    : DynamicInteractionRules.BuildNaMirrorFormula(cellRef, convertErrorsToNa);
            }
        }
        sheet.Range[
            sheet.Cells[aux.StartRow + 1, aux.StartCol],
            sheet.Cells[aux.StartRow + mirrorRows - 1, aux.StartCol + mirrorCols - 1]].Formula = formulaMatrix;

        var rebound = false;
        if (activeChartObj != null)
        {
            try { activeChartObj.Chart.DisplayBlanksAs = XlNotPlotted; } catch { /* ignore */ }
            if (rebindActiveChart)
            {
                try
                {
                    dynamic mirrorRng = sheet.Range[
                        sheet.Cells[aux.StartRow, aux.StartCol],
                        sheet.Cells[aux.StartRow + mirrorRows - 1, aux.StartCol + mirrorCols - 1]];
                    activeChartObj.Chart.SetSourceData(mirrorRng, XlColumns);
                    rebound = true;
                }
                catch { /* preserve original chart series on error */ }
            }
        }

        var res = new EngineActionResult
        {
            Success = true,
            Message = rebound
                ? $"已在右侧安全留白区生成非破坏性空值断点镜像区（{aux.Address}）并将当前图表数据源切换至镜像列（原数据与公式零修改）。"
                : $"已在右侧安全留白区生成非破坏性空值断点镜像区（{aux.Address}，原数据与公式零修改）。"
        };
        if (DynamicInteractionRules.NeedsExcel2016NaGapWarning(hostMajorVersion, hostBuildNumber))
        {
            res.Warnings.Add($"[{ErrorCodes.BoundaryDegradationWarning}] 检测到 Excel 2016 永久版：折线/散点图对 #N/A 仅支持防跌零直线桥接，无法显示空白断口。");
        }
        return res;
    }

    private static dynamic? ResolveTargetRange(object wbObj, object sheetObj, dynamic? selectionRange, dynamic? activeChartObj, out GridRect? resolvedRect)
    {
        resolvedRect = null;
        dynamic sheet = sheetObj;
        if (selectionRange != null)
        {
            try
            {
                string? addr = Convert.ToString(selectionRange.Address);
                var rect = ExcelTransactionalAuxManager.ParseA1Rect(addr);
                if (rect.HasValue)
                {
                    var used = TryGetUsedRangeRect(sheetObj);
                    var clamped = used.HasValue ? DynamicRangeExpander.ClampSelectionToUsedRange(rect.Value, used.Value) : rect.Value;
                    resolvedRect = clamped;
                    return sheet.Range[sheet.Cells[clamped.StartRow, clamped.StartCol], sheet.Cells[clamped.EndRow, clamped.EndCol]];
                }
            }
            catch { /* fall through */ }
        }

        if (activeChartObj != null)
        {
            try
            {
                string alt = Convert.ToString(activeChartObj.ShapeRange.AlternativeText) ?? string.Empty;
                var meta = MetadataEnvelope.TryExtract(alt);
                if (meta != null && !string.IsNullOrWhiteSpace(meta.SourceRange))
                {
                    var rect = ExcelTransactionalAuxManager.ParseA1Rect(meta.SourceRange);
                    if (rect.HasValue)
                    {
                        resolvedRect = rect.Value;
                        return sheet.Range[sheet.Cells[rect.Value.StartRow, rect.Value.StartCol], sheet.Cells[rect.Value.EndRow, rect.Value.EndCol]];
                    }
                }
            }
            catch { /* ignore */ }

            // Native chart fallback (§5.5): parse =SERIES(...) formula to locate contiguous source range
            try
            {
                string formula = Convert.ToString(activeChartObj.Chart.SeriesCollection(1).Formula) ?? string.Empty;
                if (DynamicInteractionRules.TryParseSeriesSourceRange(formula, out var srcSheetName, out var a1))
                {
                    dynamic wb = wbObj;
                    dynamic? srcWs = null;
                    var wsCount = Convert.ToInt32(wb.Worksheets.Count);
                    for (var i = 1; i <= wsCount; i++)
                    {
                        dynamic cand = wb.Worksheets[i];
                        if (string.Equals(Convert.ToString(cand.Name), srcSheetName, StringComparison.OrdinalIgnoreCase))
                        {
                            srcWs = cand;
                            break;
                        }
                    }
                    if (srcWs != null)
                    {
                        dynamic curRegion = srcWs.Range[a1].CurrentRegion;
                        string? crAddr = Convert.ToString(curRegion.Address);
                        var rect = ExcelTransactionalAuxManager.ParseA1Rect(crAddr);
                        if (rect.HasValue)
                        {
                            resolvedRect = rect.Value;
                            return curRegion;
                        }
                    }
                }
            }
            catch { /* ignore */ }
        }

        return null;
    }

    private static bool IsSheetProtected(object sheetObj)
    {
        try { return Convert.ToBoolean(((dynamic)sheetObj).ProtectContents); } catch { return false; }
    }

    private static bool HasMergedCells(object rangeObj)
    {
        try
        {
            var m = ((dynamic)rangeObj).MergeCells;
            return (m is bool b && b) || m == null || m is DBNull;
        }
        catch { return false; }
    }

    private static GridRect? TryGetUsedRangeRect(object sheetObj)
    {
        try
        {
            dynamic used = ((dynamic)sheetObj).UsedRange;
            if (used is null) return null;
            return new GridRect(Convert.ToInt32(used.Row), Convert.ToInt32(used.Column), Convert.ToInt32(used.Rows.Count), Convert.ToInt32(used.Columns.Count));
        }
        catch { return null; }
    }

    private static object?[,] Normalize2D(object? raw)
    {
        if (raw is object[,] arr) return arr;
        if (raw == null) return new object?[0, 0];
        return new object?[,] { { raw } };
    }

    private static bool DetectNumericColumn(object?[,] grid, int colOffset, int startRowOffset)
    {
        var rLo = grid.GetLowerBound(0);
        var cLo = grid.GetLowerBound(1);
        var rows = grid.GetLength(0);
        if (colOffset >= grid.GetLength(1)) return false;
        var numCount = 0;
        var nonBlank = 0;
        for (var r = startRowOffset; r < rows; r++)
        {
            var v = grid[rLo + r, cLo + colOffset];
            if (DataSanitizer.IsBlank(v)) continue;
            nonBlank++;
            if (v is double or int or long or decimal or float) numCount++;
        }
        return nonBlank > 0 && numCount * 2 >= nonBlank;
    }

    private static List<string> ExtractRowStrings(object?[,] grid, int rowOffset, int cols)
    {
        var list = new List<string>();
        var rLo = grid.GetLowerBound(0);
        var cLo = grid.GetLowerBound(1);
        for (var c = 0; c < cols; c++)
        {
            var text = rowOffset < grid.GetLength(0) && c < grid.GetLength(1)
                ? Convert.ToString(grid[rLo + rowOffset, cLo + c]) ?? string.Empty
                : string.Empty;
            list.Add(text);
        }
        return list;
    }

    private static List<CanvasRect> CollectOccupiedRects(dynamic sheet)
    {
        var list = new List<CanvasRect>();
        try
        {
            dynamic used = sheet.UsedRange;
            list.Add(new CanvasRect(Convert.ToDouble(used.Left), Convert.ToDouble(used.Top), Convert.ToDouble(used.Width), Convert.ToDouble(used.Height)));
        }
        catch { /* ignore */ }
        try
        {
            var count = Convert.ToInt32(sheet.ChartObjects().Count);
            for (var i = 1; i <= count; i++)
            {
                dynamic co = sheet.ChartObjects(i);
                list.Add(new CanvasRect(Convert.ToDouble(co.Left), Convert.ToDouble(co.Top), Convert.ToDouble(co.Width), Convert.ToDouble(co.Height)));
            }
        }
        catch { /* ignore */ }
        return list;
    }

    private static double GetUsedRangeRightPt(dynamic sheet)
    {
        try
        {
            dynamic used = sheet.UsedRange;
            return Convert.ToDouble(used.Left) + Convert.ToDouble(used.Width);
        }
        catch { return 320.0; }
    }
}
