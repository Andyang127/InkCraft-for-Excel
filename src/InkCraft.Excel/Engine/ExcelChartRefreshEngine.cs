using System;
using System.Collections.Generic;
using System.Linq;
using InkCraft.Core.Charts;
using InkCraft.Core.Copy;
using InkCraft.Core.Data;
using InkCraft.Core.Formula;
using InkCraft.Core.Host;
using InkCraft.Core.Layout;
using InkCraft.Core.Metadata;
using InkCraft.Core.Schemas;
using InkCraft.Core.Styling;
using InkCraft.Excel.Metadata;
using InkCraft.Excel.Poc2;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.Engine;

public sealed class CreateChartRequest
{
    public string ChartType { get; set; } = "bar_reverse";
    public string ThemeId { get; set; } = "fluent_modern";
    public string CanvasPreset { get; set; } = "standard_report";
    public string AuxMode { get; set; } = "dedicatedSheet";
    public string? Title { get; set; }
    public string SpcMode { get; set; } = "IMR";
    public bool ClampLclToZero { get; set; }
    public bool IncludeMrChart { get; set; }
    public string QuadrantCrosshairMode { get; set; } = "mean";
    public string StepMode { get; set; } = "step-after";
    public bool IncludeHiddenRows { get; set; }
    public string QuartileMode { get; set; } = "INC";
    public string HistBinMode { get; set; } = "scott";
    public double? HistBinWidth { get; set; }
    public int? HistBinCount { get; set; }
    public string RoseScaleMode { get; set; } = "area";
    public int GaugeSegments { get; set; } = 3;
    public string PanelSubtype { get; set; } = "line";
    public int PanelColumns { get; set; }
    public Func<string, bool>? ConfirmPerformanceLimit { get; set; }
}

public sealed class DirtyCheckResult
{
    public bool IsInkCraftChart { get; set; }
    public bool IsDirty { get; set; }
    public int AddedRows { get; set; }
    public int RemovedRows { get; set; }
    public string Summary { get; set; } = string.Empty;
    public string? ProposedSourceRange { get; set; }
    public InkCraftMetadata? Metadata { get; set; }
}

public sealed class EngineActionResult
{
    public bool Success { get; set; }
    public string? ErrorCode { get; set; }
    public string Message { get; set; } = string.Empty;
    public List<string> Warnings { get; } = new();
}

public static class ExcelChartRefreshEngine
{
    private static readonly HashSet<string> SupportedRefreshTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        "bar_reverse", "histogram", "boxplot", "mekko", "rose",
        "pareto", "spc", "gantt", "dumbbell", "tornado", "quadrant", "lollipop",
        "slope", "step", "bullet", "gauge"
    };
    private const int XlColumnClustered = 51;
    private const int XlColumnStacked = 52;
    private const int XlBarClustered = 57;
    private const int XlAreaStacked = 76;
    private const int XlRadarFilled = 82;
    private const int XlXYScatter = -4169;
    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlPrimary = 1;
    private const int XlColumns = 2;
    private const int XlErrorBarDirectionY = 1;
    private const int XlErrorBarIncludePlus = 2;
    private const int XlErrorBarIncludeMinus = 3;
    private const int XlErrorBarTypeCustom = -4114;

    public static EngineActionResult CreateFromSelection(dynamic wb, dynamic sheet, dynamic selectionRange, CreateChartRequest req)
    {
        if (selectionRange == null)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.EmptyOrInvalidSelection, Message = "请先选中有效数据区域。" };
        }

        try
        {
            var merged = selectionRange.MergeCells;
            if ((merged is bool mb && mb) || merged == null || merged is DBNull)
            {
                return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.MergedCellsNotSupported, Message = "选区包含合并单元格，请取消合并后重试。" };
            }
        }
        catch { /* ignore */ }

        var sheetName = Convert.ToString(sheet.Name) ?? string.Empty;
        string? rawAddr = Convert.ToString(selectionRange.Address);
        GridRect srcRect = ExcelTransactionalAuxManager.ParseA1Rect(rawAddr)
            ?? new GridRect(Convert.ToInt32(selectionRange.Row), Convert.ToInt32(selectionRange.Column),
                Convert.ToInt32(selectionRange.Rows.Count), Convert.ToInt32(selectionRange.Columns.Count));

        // Important #8: Resolve Excel ListObject BEFORE reading rawGrid so data, fingerprint, and SourceRange match 100%
        var loBinding = ExcelListObjectResolver.TryResolve((object)sheet, srcRect.StartRow, srcRect.StartCol);
        dynamic effectiveSelection = selectionRange;
        if (loBinding != null && loBinding.Cols == srcRect.Cols && loBinding.Rows >= srcRect.Rows)
        {
            srcRect = new GridRect(loBinding.StartRow, loBinding.StartCol, loBinding.Rows, loBinding.Cols);
            effectiveSelection = sheet.Range[
                sheet.Cells[srcRect.StartRow, srcRect.StartCol],
                sheet.Cells[srcRect.EndRow, srcRect.EndCol]];
        }
        else
        {
            // Whole-column / oversized selection guard (e.g. A:B = 1,048,576 rows -> clamp to UsedRange BEFORE reading .Value2)
            var usedRect = TryGetUsedRangeRect((object)sheet);
            if (usedRect.HasValue)
            {
                var clamped = DynamicRangeExpander.ClampSelectionToUsedRange(srcRect, usedRect.Value);
                if (clamped.StartRow != srcRect.StartRow || clamped.StartCol != srcRect.StartCol ||
                    clamped.Rows != srcRect.Rows || clamped.Cols != srcRect.Cols)
                {
                    srcRect = clamped;
                    effectiveSelection = sheet.Range[
                        sheet.Cells[srcRect.StartRow, srcRect.StartCol],
                        sheet.Cells[srcRect.EndRow, srcRect.EndCol]];
                }
            }
        }

        // §4.2 Step 4: Performance redline pre-check (IC-E007) BEFORE reading bulk .Value2
        if (ChartSchemaCatalog.ExceedsPerformanceRedline(srcRect.Rows, srcRect.Cols, out var perfPrompt))
        {
            var proceed = req.ConfirmPerformanceLimit != null && req.ConfirmPerformanceLimit(perfPrompt);
            if (!proceed)
            {
                return new EngineActionResult
                {
                    Success = false,
                    ErrorCode = ErrorCodes.PerformanceLimitCancelled,
                    Message = "已取消超大规模选区绘制（超出 10,000 行或 20 系列性能红线，零副作用）。"
                };
            }
        }

        object?[,] rawGrid = Normalize2D((object?)effectiveSelection.Value2);
        var totalRows = rawGrid.GetLength(0);
        var totalCols = rawGrid.GetLength(1);
        var chartDisplayName = TerminologyRegistry.GetChartTerm(req.ChartType)?.CanonicalName ?? req.ChartType;
        var minCols = GetMinColsForChart(req.ChartType);
        if (totalCols < minCols)
        {
            return new EngineActionResult
            {
                Success = false,
                ErrorCode = ErrorCodes.EmptyOrInvalidSelection,
                Message = $"图表类型「{chartDisplayName}」至少需要 {minCols} 列数据，当前仅选中 {totalCols} 列。"
            };
        }
        var hasHeader = !((string.Equals(req.ChartType, "gauge", StringComparison.OrdinalIgnoreCase)
            || string.Equals(req.ChartType, "waffle", StringComparison.OrdinalIgnoreCase)) && totalRows <= 1);

        var hiddenSkipped = 0;
        if (!req.IncludeHiddenRows && totalRows > 0)
        {
            (rawGrid, hiddenSkipped) = FilterHiddenRows((object)sheet, rawGrid, srcRect.StartRow, hasHeader);
        }

        var sanitized = DataSanitizer.Sanitize(rawGrid, new SanitizeOptions
        {
            HasHeader = hasHeader,
            NumericColumns = GetNumericColsForChart(req.ChartType, totalCols),
            MinCleanRows = GetMinCleanRowsForChart(req.ChartType)
        });

        if (!sanitized.Success)
        {
            return new EngineActionResult { Success = false, ErrorCode = sanitized.ErrorCode, Message = sanitized.ErrorMessage ?? "数据校验失败。" };
        }

        var srcA1 = ExcelTransactionalAuxManager.FormatA1Rect(srcRect);
        var id = $"IC_{req.ChartType.ToUpperInvariant()}_{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}";
        var useDedicated = string.Equals(req.AuxMode, "dedicatedSheet", StringComparison.OrdinalIgnoreCase);

        if (string.Equals(req.ChartType, "waffle", StringComparison.OrdinalIgnoreCase))
        {
            return ExcelM2ChartBinder.CreateWaffleRangeVisual((object)wb, (object)sheet, sanitized, id, req.ThemeId, useDedicated, req.Title);
        }

        BuiltAuxPayload payload;
        try
        {
            payload = BuildAuxPayload(req.ChartType, sanitized, sheetName, srcRect, req, hasHeader);
        }
        catch (Exception ex)
        {
            var msg = ex.Message;
            var errCode = msg.StartsWith("[IC-", StringComparison.Ordinal) && msg.IndexOf(']') > 4
                ? msg.Substring(1, msg.IndexOf(']') - 1)
                : ErrorCodes.InvalidNumericOrDomainValue;
            return new EngineActionResult { Success = false, ErrorCode = errCode, Message = msg };
        }

        dynamic auxSheet = useDedicated ? ExcelAuxAreaWriter.GetOrCreateSheet(wb, "_InkCraft_Data") : sheet;
        var preferredCol = useDedicated ? 1 : srcRect.StartCol + srcRect.Cols + 2;

        var aux = ExcelAuxAreaWriter.AllocateAndWrite(
            auxSheet,
            1,
            preferredCol,
            payload.Matrix,
            req.ChartType,
            payload.RefreshMode == "liveFormula" ? "实时公式" : "静态快照",
            id,
            shiftDown: useDedicated);

        ApplyAuxFormulas(auxSheet, aux, payload);

        if (string.Equals(req.ChartType, "panel", StringComparison.OrdinalIgnoreCase) && payload.M2Payload?.PanelPlan != null)
        {
            var panelOccupied = CollectOccupiedRects(sheet);
            var panelTemplateMeta = new InkCraftMetadata
            {
                SchemaVersion = 1,
                SourceSheet = new SheetIdentity { Name = sheetName },
                SourceRange = srcA1,
                AuxMode = useDedicated ? "dedicatedSheet" : "sameSheetRight",
                AuxSheet = new SheetIdentity { Name = aux.SheetName },
                AuxRange = aux.Address,
                RefreshMode = payload.RefreshMode,
                SeriesRoles = payload.Roles,
                Params = new Newtonsoft.Json.Linq.JObject { ["stepMode"] = req.StepMode },
                SourceFingerprint = sanitized.Fingerprint,
                SourceRows = srcRect.Rows,
                SourceCols = srcRect.Cols,
                ThemeId = req.ThemeId,
                CanvasPreset = req.CanvasPreset
            };
            return ExcelM2ChartBinder.CreatePanelChartGroup((object)sheet, aux, payload.M2Payload, panelOccupied, panelTemplateMeta, req.ThemeId, req.CanvasPreset);
        }

        var occupied = CollectOccupiedRects(sheet);
        var preferredLeft = Math.Max(340.0, GetUsedRangeRightPt(sheet) + 18.0);
        var slot = CanvasLayoutEngine.FindSlot(new CanvasRect(preferredLeft, 16, 480, 300), occupied, req.CanvasPreset);
        dynamic chartObj = sheet.ChartObjects().Add(slot.LeftPt, slot.TopPt, slot.WidthPt, slot.HeightPt);

        var title = !string.IsNullOrWhiteSpace(req.Title)
            ? req.Title!
            : $"{(sanitized.Headers.Count > 1 ? sanitized.Headers[1] : sanitized.Headers[0])}（墨语）";

        try
        {
            BindSeriesToAux(chartObj, req.ChartType, aux, payload, req.ThemeId, title);
        }
        catch (Exception ex)
        {
            try { chartObj.Delete(); } catch { /* ignore */ }
            GridRect? writtenRect = ExcelTransactionalAuxManager.ParseA1Rect(Convert.ToString(aux.Address));
            if (writtenRect.HasValue)
            {
                try
                {
                    var wr = writtenRect.GetValueOrDefault();
                    auxSheet.Range[auxSheet.Cells[wr.StartRow, wr.StartCol], auxSheet.Cells[wr.EndRow, wr.EndCol]].Clear();
                }
                catch { /* ignore */ }
            }
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.AuxWriteFailed, Message = $"建图失败已清理：{ex.Message}" };
        }

        var isSpcGroup = string.Equals(req.ChartType, "spc", StringComparison.OrdinalIgnoreCase)
            && payload.M1Payload?.SpcPlan?.IncludeMrChart == true;
        var groupId = isSpcGroup ? $"IC_GRP_{id}" : null;
        var mrId = isSpcGroup ? $"{id}_MR" : null;

        var meta = new InkCraftMetadata
        {
            SchemaVersion = 1,
            Id = id,
            ObjectModel = isSpcGroup ? "ChartGroup" : "Chart",
            ChartType = req.ChartType,
            GroupId = groupId,
            MemberIds = isSpcGroup ? new List<string> { id, mrId! } : new List<string>(),
            SourceSheet = new SheetIdentity { Name = sheetName },
            SourceRange = srcA1,
            AuxMode = useDedicated ? "dedicatedSheet" : "sameSheetRight",
            AuxSheet = new SheetIdentity { Name = aux.SheetName },
            AuxRange = aux.Address,
            RefreshMode = payload.RefreshMode,
            SeriesRoles = payload.Roles,
            Params = new Newtonsoft.Json.Linq.JObject
            {
                ["spcMode"] = req.SpcMode,
                ["clampLclToZero"] = req.ClampLclToZero,
                ["includeMrChart"] = req.IncludeMrChart,
                ["quadrantCrosshairMode"] = req.QuadrantCrosshairMode,
                ["stepMode"] = req.StepMode
            },
            SourceFingerprint = sanitized.Fingerprint,
            SourceRows = srcRect.Rows,
            SourceCols = srcRect.Cols,
            ThemeId = req.ThemeId,
            CanvasPreset = req.CanvasPreset
        };
        chartObj.ShapeRange.AlternativeText = MetadataEnvelope.AppendOrReplace(string.Empty, meta);

        if (isSpcGroup && payload.M1Payload?.SpcPlan != null)
        {
            var mrOccupied = CollectOccupiedRects(sheet);
            var mrSlot = CanvasLayoutEngine.FindSlot(
                new CanvasRect(slot.LeftPt, slot.TopPt + slot.HeightPt + 14.0, slot.WidthPt, Math.Max(180.0, slot.HeightPt * 0.65)),
                mrOccupied,
                req.CanvasPreset);
            dynamic mrObj = sheet.ChartObjects().Add(mrSlot.LeftPt, mrSlot.TopPt, mrSlot.WidthPt, Math.Max(180.0, slot.HeightPt * 0.65));
            ExcelM1ChartBinder.BindSpcMrSubchart(mrObj, aux, payload.M1Payload.SpcPlan, req.ThemeId, title);
            var mrMeta = new InkCraftMetadata
            {
                SchemaVersion = 1,
                Id = mrId!,
                ObjectModel = "ChartGroup",
                ChartType = "spc_mr",
                GroupId = groupId,
                MemberIds = new List<string> { id, mrId! },
                SourceSheet = new SheetIdentity { Name = sheetName },
                SourceRange = srcA1,
                AuxMode = meta.AuxMode,
                AuxSheet = meta.AuxSheet,
                AuxRange = aux.Address,
                RefreshMode = payload.RefreshMode,
                SeriesRoles = new List<SeriesRoleEntry>
                {
                    new() { Index = 1, Role = "primary" },
                    new() { Index = 2, Role = "referenceLine" },
                    new() { Index = 3, Role = "referenceLine" },
                    new() { Index = 4, Role = "outlier" }
                },
                Params = meta.Params,
                SourceFingerprint = sanitized.Fingerprint,
                SourceRows = srcRect.Rows,
                SourceCols = srcRect.Cols,
                ThemeId = req.ThemeId,
                CanvasPreset = req.CanvasPreset
            };
            mrObj.ShapeRange.AlternativeText = MetadataEnvelope.AppendOrReplace(string.Empty, mrMeta);
        }

        var res = new EngineActionResult
        {
            Success = true,
            Message = $"已基于当前选区生成「{chartDisplayName}」（{sanitized.CleanRows.Count} 行有效数据，零遮挡落位）。"
        };
        if (hiddenSkipped > 0) res.Warnings.Add($"已按设置排除 {hiddenSkipped} 行筛选/隐藏数据。");
        foreach (var w in sanitized.Warnings) res.Warnings.Add(w.Message);
        foreach (var w in payload.CalcWarnings) res.Warnings.Add(w);
        return res;
    }

    public static DirtyCheckResult CheckDirty(dynamic wb, dynamic chartObj)
    {
        string alt = string.Empty;
        try { alt = Convert.ToString(chartObj.ShapeRange.AlternativeText) ?? string.Empty; } catch { /* ignore */ }
        var meta = MetadataEnvelope.TryExtract(alt);
        if (meta == null || meta.SourceSheet == null || string.IsNullOrWhiteSpace(meta.SourceRange))
        {
            return new DirtyCheckResult { IsInkCraftChart = false, IsDirty = false, Summary = "非墨语受控图表" };
        }

        dynamic? srcSheet = FindSheetByName(wb, meta.SourceSheet.Name);
        var prevRect = ExcelTransactionalAuxManager.ParseA1Rect(meta.SourceRange);
        if (srcSheet is null || !prevRect.HasValue)
        {
            return new DirtyCheckResult { IsInkCraftChart = true, IsDirty = false, Summary = "源工作表或区域不可用", Metadata = meta };
        }

        var rect = prevRect.GetValueOrDefault();
        var (change, probeGrid) = ProbeContiguousSource((object)srcSheet, rect);

        if (change.Status == RangeChangeStatus.EmptyDegenerate)
        {
            return new DirtyCheckResult { IsInkCraftChart = true, IsDirty = true, RemovedRows = change.RemovedRows, Summary = "源数据区已清空", Metadata = meta };
        }

        var slice = SliceTopRows(probeGrid, change.NewRect.Rows);
        var sanitized = DataSanitizer.Sanitize(slice, new SanitizeOptions
        {
            HasHeader = true,
            NumericColumns = GetNumericColsForChart(meta.ChartType, rect.Cols),
            MinCleanRows = 1
        });
        var fpChanged = !string.IsNullOrEmpty(meta.SourceFingerprint) &&
                        !string.Equals(sanitized.Fingerprint, meta.SourceFingerprint, StringComparison.Ordinal);
        var isDirty = change.Status != RangeChangeStatus.Unchanged || fpChanged;

        var summary = change.Status switch
        {
            RangeChangeStatus.Expanded => $"源数据新增 +{change.AddedRows} 行，点击一键无损刷新",
            RangeChangeStatus.Shrunk => $"源数据减少 -{change.RemovedRows} 行，点击一键无损刷新",
            _ => fpChanged ? "源数据数值已变更，点击一键无损刷新" : "源数据同步最新"
        };

        return new DirtyCheckResult
        {
            IsInkCraftChart = true,
            IsDirty = isDirty,
            AddedRows = change.AddedRows,
            RemovedRows = change.RemovedRows,
            Summary = summary,
            ProposedSourceRange = ExcelTransactionalAuxManager.FormatA1Rect(change.NewRect),
            Metadata = meta
        };
    }

    public static EngineActionResult RefreshChart(dynamic wb, dynamic chartObj)
    {
        string alt = string.Empty;
        try { alt = Convert.ToString(chartObj.ShapeRange.AlternativeText) ?? string.Empty; } catch { /* ignore */ }
        var meta = MetadataEnvelope.TryExtract(alt);
        if (meta == null || meta.SourceSheet == null || string.IsNullOrWhiteSpace(meta.SourceRange))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.UnsupportedObjectType, Message = "未检测到墨语图表元数据。" };
        }

        // Critical #1: Allowlist supported chart types & reject self-referential demo aux blocks before any mutation
        if (!SupportedRefreshTypes.Contains(meta.ChartType))
        {
            if (string.Equals(meta.ChartType, "spc_mr", StringComparison.OrdinalIgnoreCase))
            {
                return new EngineActionResult
                {
                    Success = false,
                    ErrorCode = ErrorCodes.UnsupportedObjectType,
                    Message = "当前选中为 I-MR 移动极差副图，请选中对应的 I 控制图主图执行联动刷新。"
                };
            }
            if (string.Equals(meta.ChartType, "panel", StringComparison.OrdinalIgnoreCase))
            {
                return new EngineActionResult
                {
                    Success = false,
                    ErrorCode = ErrorCodes.UnsupportedObjectType,
                    Message = "面板图组暂不支持原地增删子图刷新，请选中最新数据区重新生成面板图组。"
                };
            }
            var termLabel = TerminologyRegistry.GetChartTerm(meta.ChartType)?.CanonicalName ?? meta.ChartType;
            return new EngineActionResult
            {
                Success = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = $"图表类型「{termLabel}」当前不支持自动增量刷新，已保持原图不变。"
            };
        }
        if (meta.AuxSheet != null &&
            string.Equals(meta.SourceSheet.Name, meta.AuxSheet.Name, StringComparison.OrdinalIgnoreCase) &&
            string.Equals(meta.SourceRange.Replace("$", ""), meta.AuxRange.Replace("$", ""), StringComparison.OrdinalIgnoreCase))
        {
            return new EngineActionResult
            {
                Success = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = "该样板图无独立源数据区（源区与辅助区重合），已跳过刷新以保护图表结构。"
            };
        }

        dynamic? srcSheet = FindSheetByName(wb, meta.SourceSheet.Name);
        dynamic? auxSheet = FindSheetByName(wb, meta.AuxSheet?.Name ?? meta.SourceSheet.Name);
        var prevRect = ExcelTransactionalAuxManager.ParseA1Rect(meta.SourceRange);
        var curAuxRect = ExcelTransactionalAuxManager.ParseA1Rect(meta.AuxRange);
        if (srcSheet is null || auxSheet is null || !prevRect.HasValue || !curAuxRect.HasValue)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.AuxWriteFailed, Message = "源区域或辅助区域定位失败。" };
        }

        var rect = prevRect.GetValueOrDefault();
        var auxRect = curAuxRect.GetValueOrDefault();
        var (change, probeGrid) = ProbeContiguousSource((object)srcSheet, rect);
        if (change.Status == RangeChangeStatus.EmptyDegenerate)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.InsufficientSampleOrStat, Message = "源数据区为空，已中止刷新并保留原图表完好。" };
        }

        // Important #9: Check MergeCells on newRect before mutating anything
        try
        {
            dynamic newRng = srcSheet.Range[
                srcSheet.Cells[change.NewRect.StartRow, change.NewRect.StartCol],
                srcSheet.Cells[change.NewRect.EndRow, change.NewRect.EndCol]];
            var merged = newRng.MergeCells;
            if ((merged is bool mb && mb) || merged == null || merged is DBNull)
            {
                return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.MergedCellsNotSupported, Message = "源数据区包含合并单元格，已中止刷新并保留原图表完好。" };
            }
        }
        catch { /* ignore */ }

        var slice = SliceTopRows(probeGrid, change.NewRect.Rows);
        var refreshHasHeader = !((string.Equals(meta.ChartType, "gauge", StringComparison.OrdinalIgnoreCase)
            || string.Equals(meta.ChartType, "waffle", StringComparison.OrdinalIgnoreCase)) && slice.GetLength(0) <= 1);
        var sanitized = DataSanitizer.Sanitize(slice, new SanitizeOptions
        {
            HasHeader = refreshHasHeader,
            NumericColumns = GetNumericColsForChart(meta.ChartType, rect.Cols),
            MinCleanRows = GetMinCleanRowsForChart(meta.ChartType)
        });
        if (!sanitized.Success)
        {
            return new EngineActionResult { Success = false, ErrorCode = sanitized.ErrorCode, Message = $"{sanitized.ErrorMessage} 已保留原图表不受影响。" };
        }

        var savedState = ExcelChartStatePreserver.Capture(chartObj);
        var newSrcA1 = ExcelTransactionalAuxManager.FormatA1Rect(change.NewRect);
        var refreshReq = new CreateChartRequest
        {
            ChartType = meta.ChartType,
            SpcMode = meta.Params?["spcMode"]?.ToString() ?? "IMR",
            ClampLclToZero = meta.Params?["clampLclToZero"]?.ToObject<bool>() ?? false,
            IncludeMrChart = meta.Params?["includeMrChart"]?.ToObject<bool>() ?? false,
            QuadrantCrosshairMode = meta.Params?["quadrantCrosshairMode"]?.ToString() ?? "mean",
            StepMode = meta.Params?["stepMode"]?.ToString() ?? "step-after"
        };
        BuiltAuxPayload payload;
        try
        {
            payload = BuildAuxPayload(meta.ChartType, sanitized, meta.SourceSheet.Name, change.NewRect, refreshReq, refreshHasHeader);
        }
        catch (Exception ex)
        {
            var msg = ex.Message;
            var errCode = msg.StartsWith("[IC-", StringComparison.Ordinal) && msg.IndexOf(']') > 4
                ? msg.Substring(1, msg.IndexOf(']') - 1)
                : ErrorCodes.InvalidNumericOrDomainValue;
            return new EngineActionResult { Success = false, ErrorCode = errCode, Message = $"{msg} 已保留原图表不受影响。" };
        }

        var tx = ExcelTransactionalAuxManager.PrepareUpdate(
            wb,
            auxSheet,
            auxRect,
            payload.Matrix,
            meta.ChartType,
            payload.RefreshMode == "liveFormula" ? "实时公式" : "静态快照",
            meta.Id);

        try
        {
            ApplyAuxFormulas(tx.Placement.Sheet, tx.Placement, payload);

            var themeId = meta.ThemeId ?? "fluent_modern";
            BindSeriesToAux(chartObj, meta.ChartType, tx.Placement, payload, themeId, string.IsNullOrEmpty(savedState.TitleText) ? "数据分析图表" : savedState.TitleText);

            // Commit cleanup ONLY AFTER rebind succeeds
            tx.FinalizeAfterRebind();

            ExcelChartStatePreserver.Restore(chartObj, savedState);

            meta.SourceRange = newSrcA1;
            meta.AuxMode = string.Equals(tx.Placement.SheetName, "_InkCraft_Data", StringComparison.OrdinalIgnoreCase) ? "dedicatedSheet" : meta.AuxMode;
            meta.AuxSheet = new SheetIdentity { Name = tx.Placement.SheetName };
            meta.AuxRange = tx.Placement.Address;
            meta.RefreshMode = payload.RefreshMode;
            meta.SeriesRoles = payload.Roles;
            meta.SourceFingerprint = sanitized.Fingerprint;
            meta.SourceRows = change.NewRect.Rows;
            meta.SourceCols = change.NewRect.Cols;

            chartObj.ShapeRange.AlternativeText = MetadataEnvelope.AppendOrReplace(savedState.UserAltTextPrefix, meta);

            var res = new EngineActionResult
            {
                Success = true,
                Message = $"图表已无损刷新（当前有效数据 {sanitized.CleanRows.Count} 行，范围 {newSrcA1}）。"
            };
            foreach (var w in sanitized.Warnings) res.Warnings.Add(w.Message);
            foreach (var w in payload.CalcWarnings) res.Warnings.Add(w);
            return res;
        }
        catch (Exception ex)
        {
            tx.RollbackOnRebindError();
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.AuxWriteFailed, Message = $"刷新已回滚：{ex.Message}" };
        }
    }

    private sealed class BuiltAuxPayload
    {
        public object[,] Matrix { get; set; } = new object[0, 0];
        public List<SeriesRoleEntry> Roles { get; set; } = new();
        public string RefreshMode { get; set; } = "staticSnapshot";
        public object[,]? Formulas { get; set; }
        public BoxplotPlan? BoxPlan { get; set; }
        public M1BuiltPayload? M1Payload { get; set; }
        public M2BuiltPayload? M2Payload { get; set; }
        public List<string> CalcWarnings { get; } = new();
    }

    private static void ApplyAuxFormulas(dynamic auxSheet, AuxPlacement aux, BuiltAuxPayload payload)
    {
        if (payload.Formulas != null)
        {
            auxSheet.Range[
                auxSheet.Cells[aux.StartRow + 1, aux.StartCol + 1],
                auxSheet.Cells[aux.StartRow + payload.Formulas.GetLength(0), aux.StartCol + 1]].Formula = payload.Formulas;
        }
        if (payload.M2Payload?.FormulaBlock != null)
        {
            var fb = payload.M2Payload.FormulaBlock;
            var fRows = fb.Formulas.GetLength(0);
            var fCols = fb.Formulas.GetLength(1);
            auxSheet.Range[
                auxSheet.Cells[aux.StartRow + 1, aux.StartCol + fb.StartColOffset],
                auxSheet.Cells[aux.StartRow + fRows, aux.StartCol + fb.StartColOffset + fCols - 1]].Formula = fb.Formulas;
        }
    }

    private static BuiltAuxPayload BuildAuxPayload(string chartType, SanitizedTableResult sanitized, string sourceSheetName, GridRect sourceRect, CreateChartRequest req, bool hasHeader = true)
    {
        if (ExcelM1ChartBinder.IsM1BinderType(chartType))
        {
            var m1 = ExcelM1ChartBinder.BuildPayload(chartType, sanitized, req);
            var outPayload = new BuiltAuxPayload
            {
                Matrix = m1.Matrix,
                Roles = m1.Roles,
                RefreshMode = m1.RefreshMode,
                M1Payload = m1
            };
            outPayload.CalcWarnings.AddRange(m1.Warnings);
            return outPayload;
        }

        if (ExcelM2ChartBinder.IsM2BinderType(chartType))
        {
            var m2 = ExcelM2ChartBinder.BuildPayload(chartType, sanitized, sourceSheetName, sourceRect, hasHeader, req);
            var outPayload = new BuiltAuxPayload
            {
                Matrix = m2.Matrix,
                Roles = m2.Roles,
                RefreshMode = m2.RefreshMode,
                M2Payload = m2
            };
            outPayload.CalcWarnings.AddRange(m2.Warnings);
            return outPayload;
        }

        if (chartType == "histogram")
        {
            // Skip header row (StartRow + 1) so numeric headers are never counted in COUNTIFS
            var dataRect = sourceRect.Rows > 1
                ? new GridRect(sourceRect.StartRow + 1, sourceRect.StartCol, sourceRect.Rows - 1, 1)
                : sourceRect;
            var dataRangeA1 = ExcelTransactionalAuxManager.FormatA1Rect(dataRect);
            var vals = sanitized.CleanRows.Select(r => Convert.ToDouble(r[0])).ToArray();
            var hMode = string.Equals(req.HistBinMode, "binWidth", StringComparison.OrdinalIgnoreCase)
                ? HistogramBinMode.BinWidth
                : (string.Equals(req.HistBinMode, "binCount", StringComparison.OrdinalIgnoreCase)
                    ? HistogramBinMode.BinCount
                    : HistogramBinMode.AutoScott);
            var res = HistogramCalculator.Calculate(vals, new HistogramOptions
            {
                SourceRangeRef = SheetNameEscaper.BuildRangeRef(sourceSheetName, dataRangeA1),
                Mode = hMode,
                BinWidth = req.HistBinWidth,
                BinCount = req.HistBinCount
            });
            if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
            var m = new object[res.Value!.Bins.Count + 1, 2];
            var f = new object[res.Value.Bins.Count, 1];
            m[0, 0] = "分箱区间"; m[0, 1] = "频数(COUNTIFS)";
            for (var i = 0; i < res.Value.Bins.Count; i++)
            {
                m[i + 1, 0] = res.Value.Bins[i].Label;
                m[i + 1, 1] = res.Value.Bins[i].Count;
                f[i, 0] = res.Value.Bins[i].CountIfsFormula;
            }
            return new BuiltAuxPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "liveFormula", Formulas = f };
        }

        if (chartType == "boxplot")
        {
            var groups = new List<BoxplotGroupInput>();
            for (var c = 0; c < sanitized.Headers.Count; c++)
            {
                var colIdx = c;
                groups.Add(new BoxplotGroupInput
                {
                    Name = sanitized.Headers[c],
                    Values = sanitized.CleanRows.Select(r => Convert.ToDouble(r[colIdx])).ToArray()
                });
            }
            var qMode = string.Equals(req.QuartileMode, "EXC", StringComparison.OrdinalIgnoreCase)
                ? QuartileMode.Exclusive
                : QuartileMode.Inclusive;
            var res = BoxplotCalculator.Calculate(groups, new BoxplotOptions { QuartileMode = qMode });
            if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
            var bPlan = res.Value!;
            var m = new object[bPlan.Groups.Count + 1, 7];
            m[0, 0] = "分组"; m[0, 1] = "底座(Q1)"; m[0, 2] = "下箱体"; m[0, 3] = "上箱体"; m[0, 4] = "下须误差"; m[0, 5] = "上须误差"; m[0, 6] = "均值";
            for (var i = 0; i < bPlan.Groups.Count; i++)
            {
                var g = bPlan.Groups[i];
                m[i + 1, 0] = g.Name;
                m[i + 1, 1] = g.BaseSpacer;
                m[i + 1, 2] = g.LowerBoxHeight;
                m[i + 1, 3] = g.UpperBoxHeight;
                m[i + 1, 4] = g.LowerWhiskerError;
                m[i + 1, 5] = g.UpperWhiskerError;
                m[i + 1, 6] = g.Mean - bPlan.BaselineOffset;
            }
            var bp = new BuiltAuxPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot", BoxPlan = bPlan };
            foreach (var w in res.Warnings) bp.CalcWarnings.Add(w.Message);
            return bp;
        }

        if (chartType == "mekko")
        {
            var items = sanitized.CleanRows.Select(r => new MekkoItemInput
            {
                Name = Convert.ToString(r[0]) ?? string.Empty,
                Width = Convert.ToDouble(r[1]),
                Height = r.Length > 2 ? Convert.ToDouble(r[2]) : Convert.ToDouble(r[1])
            }).ToArray();
            var res = MekkoCalculator.Calculate(items);
            if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
            var p = res.Value!;
            var m = new object[p.MatrixRows.Count + 1, p.Categories.Count + 1];
            m[0, 0] = "";
            for (var c = 0; c < p.Categories.Count; c++) m[0, c + 1] = p.Categories[c].Name;
            for (var r = 0; r < p.MatrixRows.Count; r++)
            {
                m[r + 1, 0] = $"{r + 1}%";
                for (var c = 0; c < p.Categories.Count; c++) m[r + 1, c + 1] = p.MatrixRows[r][c];
            }
            return new BuiltAuxPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot" };
        }

        if (chartType == "rose")
        {
            var items = sanitized.CleanRows.Select(r => new RoseItemInput
            {
                Name = Convert.ToString(r[0]) ?? string.Empty,
                Value = Convert.ToDouble(r[1])
            }).ToArray();
            var rScale = string.Equals(req.RoseScaleMode, "radius", StringComparison.OrdinalIgnoreCase)
                ? RoseScalingMode.Radius
                : RoseScalingMode.Area;
            var res = RoseCalculator.Calculate(items, new RoseOptions { Scaling = rScale, TotalVertices = 360 });
            if (!res.Success) throw new InvalidOperationException($"[{res.ErrorCode}] {res.ErrorMessage}");
            var p = res.Value!;
            var m = new object[p.Vertices.Count + 1, p.Sectors.Count + 1];
            m[0, 0] = "";
            for (var s = 0; s < p.Sectors.Count; s++) m[0, s + 1] = p.Sectors[s].Name;
            for (var r = 0; r < p.Vertices.Count; r++)
            {
                var v = p.Vertices[r];
                m[r + 1, 0] = v.Label;
                for (var s = 0; s < p.Sectors.Count; s++) m[r + 1, s + 1] = s == v.SectorIndex ? v.Radius : 0.0;
            }
            return new BuiltAuxPayload { Matrix = m, Roles = res.SeriesRoles, RefreshMode = "staticSnapshot" };
        }

        // Default: bar_reverse sorted descending
        var sorted = sanitized.CleanRows.OrderByDescending(r => Convert.ToDouble(r[1])).ToList();
        var bm = new object[sorted.Count + 1, 2];
        bm[0, 0] = sanitized.Headers.Count > 0 ? sanitized.Headers[0] : "类别";
        bm[0, 1] = sanitized.Headers.Count > 1 ? sanitized.Headers[1] : "数值";
        for (var i = 0; i < sorted.Count; i++)
        {
            bm[i + 1, 0] = Convert.ToString(sorted[i][0]) ?? string.Empty;
            bm[i + 1, 1] = Convert.ToDouble(sorted[i][1]);
        }
        return new BuiltAuxPayload { Matrix = bm, Roles = new List<SeriesRoleEntry> { new() { Index = 1, Role = "primary" } }, RefreshMode = "staticSnapshot" };
    }

    private static void BindSeriesToAux(dynamic chartObj, string chartType, AuxPlacement aux, BuiltAuxPayload payload, string themeId, string title)
    {
        if (ExcelM1ChartBinder.IsM1BinderType(chartType) && payload.M1Payload != null)
        {
            ExcelM1ChartBinder.BindChart(chartObj, chartType, aux, payload.M1Payload, themeId, title);
            return;
        }

        if (ExcelM2ChartBinder.IsM2BinderType(chartType) && payload.M2Payload != null)
        {
            ExcelM2ChartBinder.BindChart(chartObj, chartType, aux, payload.M2Payload, themeId, title);
            return;
        }

        dynamic ch = chartObj.Chart;
        dynamic ws = aux.Sheet;
        var theme = ThemeRegistry.GetTheme(themeId);

        if (chartType == "rose")
        {
            ch.ChartType = XlRadarFilled;
            while (Convert.ToInt32(ch.SeriesCollection().Count) > 0) ch.SeriesCollection(1).Delete();
            dynamic labelRange = ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol], ws.Cells[aux.StartRow + aux.Rows - 1, aux.StartCol]];
            for (var s = 0; s < aux.Cols - 1; s++)
            {
                dynamic ser = ch.SeriesCollection().NewSeries();
                ser.Name = ws.Cells[aux.StartRow, aux.StartCol + 1 + s];
                ser.XValues = labelRange;
                ser.Values = ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol + 1 + s], ws.Cells[aux.StartRow + aux.Rows - 1, aux.StartCol + 1 + s]];
                ser.Format.Fill.ForeColor.RGB = theme.SeriesRgb[s % theme.SeriesRgb.Length];
                ser.Format.Line.Visible = 0;
            }
            ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: true);
            ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
            try { ch.Axes(XlValue).TickLabelPosition = -4142; } catch { /* ignore */ }
            return;
        }

        if (chartType == "boxplot" && payload.BoxPlan != null)
        {
            var bPlan = payload.BoxPlan;
            // Important #7: Explicitly clear prior combo/scatter series before rebinding so removed outliers never linger!
            while (Convert.ToInt32(ch.SeriesCollection().Count) > 0) ch.SeriesCollection(1).Delete();
            ch.ChartType = XlColumnStacked;
            ch.SetSourceData(ws.Range[ws.Cells[aux.StartRow, aux.StartCol], ws.Cells[aux.StartRow + bPlan.Groups.Count, aux.StartCol + 3]], XlColumns);
            ch.ChartGroups(1).GapWidth = 110;
            ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: false);
            var yTitle = bPlan.BaselineOffset != 0.0 ? $"观测值（已偏移 +{Math.Abs(bPlan.BaselineOffset)}）" : "观测值";
            ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
            ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, axisTitle: yTitle);

            dynamic sBase = ch.SeriesCollection(1);
            sBase.Format.Fill.Visible = 0;
            sBase.Format.Line.Visible = 0;
            sBase.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludeMinus, XlErrorBarTypeCustom, 0,
                ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol + 4], ws.Cells[aux.StartRow + bPlan.Groups.Count, aux.StartCol + 4]]);
            try
            {
                sBase.ErrorBars.EndStyle = 1;
                sBase.ErrorBars.Format.Line.ForeColor.RGB = ExcelChartThemeStyler.TitleColor;
                sBase.ErrorBars.Format.Line.Weight = 1.25f;
            }
            catch { /* ignore */ }

            dynamic sLow = ch.SeriesCollection(2);
            sLow.Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x9E, 0xCA, 0xE1);
            sLow.Format.Line.Visible = 1;
            sLow.Format.Line.ForeColor.RGB = theme.SeriesRgb[0];
            sLow.Format.Line.Weight = 1.25f;

            dynamic sHigh = ch.SeriesCollection(3);
            sHigh.Format.Fill.ForeColor.RGB = ExcelAuxAreaWriter.Rgb(0x6B, 0xAE, 0xD6);
            sHigh.Format.Line.Visible = 1;
            sHigh.Format.Line.ForeColor.RGB = theme.SeriesRgb[0];
            sHigh.Format.Line.Weight = 1.25f;
            sHigh.ErrorBar(XlErrorBarDirectionY, XlErrorBarIncludePlus, XlErrorBarTypeCustom,
                ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol + 5], ws.Cells[aux.StartRow + bPlan.Groups.Count, aux.StartCol + 5]], 0);
            try
            {
                sHigh.ErrorBars.EndStyle = 1;
                sHigh.ErrorBars.Format.Line.ForeColor.RGB = ExcelChartThemeStyler.TitleColor;
                sHigh.ErrorBars.Format.Line.Weight = 1.25f;
            }
            catch { /* ignore */ }

            dynamic sMean = ch.SeriesCollection().NewSeries();
            sMean.ChartType = XlXYScatter;
            sMean.Name = "均值";
            sMean.XValues = Enumerable.Range(1, bPlan.Groups.Count).Select(i => (object)(double)i).ToArray();
            sMean.Values = ws.Range[ws.Cells[aux.StartRow + 1, aux.StartCol + 6], ws.Cells[aux.StartRow + bPlan.Groups.Count, aux.StartCol + 6]];
            try
            {
                sMean.MarkerStyle = 2; // xlMarkerStyleDiamond
                sMean.MarkerSize = 7;
                sMean.MarkerForegroundColor = ExcelChartThemeStyler.TitleColor;
                sMean.MarkerBackgroundColor = ExcelAuxAreaWriter.Rgb(0xFF, 0xFF, 0xFF);
            }
            catch { /* ignore */ }

            var outX = new List<object>();
            var outY = new List<object>();
            for (var i = 0; i < bPlan.Groups.Count; i++)
            {
                foreach (var ov in bPlan.Groups[i].Outliers)
                {
                    outX.Add((double)(i + 1));
                    outY.Add(ov - bPlan.BaselineOffset);
                }
            }
            if (outX.Count > 0)
            {
                dynamic sOut = ch.SeriesCollection().NewSeries();
                sOut.ChartType = XlXYScatter;
                sOut.Name = "离群点";
                sOut.XValues = outX.ToArray();
                sOut.Values = outY.ToArray();
                try
                {
                    sOut.MarkerStyle = 8; // xlMarkerStyleCircle
                    sOut.MarkerSize = 7;
                    sOut.MarkerForegroundColor = theme.AlertRgb;
                    sOut.MarkerBackgroundColor = theme.AlertRgb;
                }
                catch { /* ignore */ }
            }
            return;
        }

        dynamic dataRng = ws.Range[ws.Cells[aux.StartRow, aux.StartCol], ws.Cells[aux.StartRow + aux.Rows - 1, aux.StartCol + aux.Cols - 1]];
        if (chartType == "histogram")
        {
            ch.ChartType = XlColumnClustered;
            ch.SetSourceData(dataRng, XlColumns);
            ch.ChartGroups(1).GapWidth = 0;
            ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: false);
            ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
            ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, numberFormat: "0");
            ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = theme.SeriesRgb[0];
            ExcelChartThemeStyler.StyleDataLabels(ch.SeriesCollection(1), numberFormat: "0", position: 2);
        }
        else if (chartType == "mekko")
        {
            ch.ChartType = XlAreaStacked;
            ch.SetSourceData(dataRng, XlColumns);
            ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: true);
            ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
            ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
            try { ch.Axes(XlCategory).TickLabelSpacing = 20; } catch { /* ignore */ }
            for (var c = 1; c <= aux.Cols - 1; c++)
            {
                ch.SeriesCollection(c).Format.Fill.ForeColor.RGB = theme.SeriesRgb[(c - 1) % theme.SeriesRgb.Length];
            }
        }
        else
        {
            ch.ChartType = XlBarClustered;
            ch.SetSourceData(dataRng, XlColumns);
            ch.ChartGroups(1).GapWidth = 65;
            ExcelChartThemeStyler.ApplyBaseStyle(ch, title, 13.5f, showLegend: false);
            ExcelChartThemeStyler.StyleAxis(ch, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
            ExcelChartThemeStyler.StyleAxis(ch, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false);
            ch.Axes(XlCategory).ReversePlotOrder = true;
            ch.Axes(XlValue).TickLabelPosition = 4;
            ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = theme.SeriesRgb[0];
            ExcelChartThemeStyler.StyleDataLabels(ch.SeriesCollection(1), position: 2);
        }
    }

    private static int GetMinColsForChart(string chartType)
    {
        if (ExcelM1ChartBinder.IsM1BinderType(chartType)) return ExcelM1ChartBinder.GetMinCols(chartType);
        if (ExcelM2ChartBinder.IsM2BinderType(chartType)) return ExcelM2ChartBinder.GetMinCols(chartType);
        return chartType == "histogram" || chartType == "boxplot" ? 1 : 2;
    }

    private static int GetMinCleanRowsForChart(string chartType) =>
        ExcelM2ChartBinder.IsM2BinderType(chartType) ? ExcelM2ChartBinder.GetMinCleanRows(chartType) : 2;

    private static (RangeChangePlan change, object?[,] probeGrid) ProbeContiguousSource(object srcSheetObj, GridRect prevRect)
    {
        dynamic srcSheet = srcSheetObj;
        const int maxRow = 1048576;
        const int maxExtra = 5000;
        var chunkExtra = 200;
        var lastGrid = new object?[0, 0];
        var lastChange = new RangeChangePlan { Status = RangeChangeStatus.EmptyDegenerate, PreviousRect = prevRect, NewRect = prevRect };

        while (chunkExtra <= maxExtra)
        {
            var endRow = Math.Min(maxRow, prevRect.StartRow + prevRect.Rows + chunkExtra - 1);
            dynamic rng = srcSheet.Range[
                srcSheet.Cells[prevRect.StartRow, prevRect.StartCol],
                srcSheet.Cells[endRow, prevRect.StartCol + prevRect.Cols - 1]];
            lastGrid = Normalize2D(rng.Value2);
            lastChange = DynamicRangeExpander.Detect(prevRect, lastGrid, prevRect.StartRow, prevRect.StartCol);
            if (lastChange.NewRect.Rows < lastGrid.GetLength(0) || endRow >= maxRow)
            {
                break;
            }
            chunkExtra *= 2;
        }

        return (lastChange, lastGrid);
    }

    private static int[] GetNumericColsForChart(string chartType, int totalCols)
    {
        if (ExcelM1ChartBinder.IsM1BinderType(chartType)) return ExcelM1ChartBinder.GetNumericCols(chartType, totalCols);
        if (ExcelM2ChartBinder.IsM2BinderType(chartType)) return ExcelM2ChartBinder.GetNumericCols(chartType, totalCols);
        if (chartType == "histogram") return new[] { 0 };
        if (chartType == "mekko") return totalCols >= 3 ? new[] { 1, 2 } : new[] { 1 };
        if (chartType == "boxplot") return Enumerable.Range(0, totalCols).ToArray();
        return totalCols >= 2 ? new[] { 1 } : new[] { 0 };
    }

    private static GridRect? TryGetUsedRangeRect(object sheetObj)
    {
        try
        {
            dynamic sheet = sheetObj;
            dynamic used = sheet.UsedRange;
            if (used is null) return null;
            var r = Convert.ToInt32(used.Row);
            var c = Convert.ToInt32(used.Column);
            var rows = Convert.ToInt32(used.Rows.Count);
            var cols = Convert.ToInt32(used.Columns.Count);
            return rows > 0 && cols > 0 ? new GridRect(r, c, rows, cols) : null;
        }
        catch
        {
            return null;
        }
    }

    private static (object?[,] Filtered, int Skipped) FilterHiddenRows(object sheetObj, object?[,] rawGrid, int startRow, bool hasHeader)
    {
        var totalRows = rawGrid.GetLength(0);
        var totalCols = rawGrid.GetLength(1);
        var rLo = rawGrid.GetLowerBound(0);
        var cLo = rawGrid.GetLowerBound(1);
        var keepIndices = new List<int>(totalRows);
        var skipped = 0;
        dynamic sheet = sheetObj;

        for (var r = 0; r < totalRows; r++)
        {
            if (hasHeader && r == 0)
            {
                keepIndices.Add(r);
                continue;
            }
            var isHidden = false;
            try
            {
                isHidden = Convert.ToBoolean(sheet.Rows[startRow + r].Hidden);
            }
            catch { /* ignore on mocks or hosts without Rows.Hidden */ }

            if (isHidden) skipped++;
            else keepIndices.Add(r);
        }

        if (skipped == 0) return (rawGrid, 0);

        var filtered = new object?[keepIndices.Count, totalCols];
        for (var i = 0; i < keepIndices.Count; i++)
        {
            var srcR = keepIndices[i];
            for (var c = 0; c < totalCols; c++)
            {
                filtered[i, c] = rawGrid[rLo + srcR, cLo + c];
            }
        }
        return (filtered, skipped);
    }

    private static object?[,] Normalize2D(object? raw)
    {
        if (raw is object[,] arr) return arr;
        if (raw == null) return new object?[0, 0];
        return new object?[,] { { raw } };
    }

    private static object?[,] SliceTopRows(object?[,] grid, int rows)
    {
        var rLo = grid.GetLowerBound(0);
        var cLo = grid.GetLowerBound(1);
        var take = Math.Min(rows, grid.GetLength(0));
        var cols = grid.GetLength(1);
        var outArr = new object?[take, cols];
        for (var r = 0; r < take; r++)
        {
            for (var c = 0; c < cols; c++) outArr[r, c] = grid[rLo + r, cLo + c];
        }
        return outArr;
    }

    private static dynamic? FindSheetByName(dynamic wb, string name)
    {
        foreach (dynamic ws in wb.Worksheets)
        {
            if (string.Equals(Convert.ToString(ws.Name), name, StringComparison.OrdinalIgnoreCase)) return ws;
        }
        return null;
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

    /// <summary>
    /// M3 Safe Cleanup: Deletes a managed InkCraft Chart or entire ChartGroup (all members sharing groupId)
    /// and clears its auxiliary block without ever touching unrelated user charts.
    /// </summary>
    public static EngineActionResult DeleteManagedObjectOrGroup(dynamic wb, dynamic sheet, dynamic chartObj)
    {
        string alt = string.Empty;
        try { alt = Convert.ToString(chartObj.ShapeRange.AlternativeText) ?? string.Empty; } catch { /* ignore */ }
        var meta = MetadataEnvelope.TryExtract(alt);
        if (meta == null)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = "当前图表非墨语受控对象，已跳过删除以防误删。" };
        }

        var targets = new List<object>();
        if (!string.IsNullOrWhiteSpace(meta.GroupId))
        {
            try
            {
                var count = Convert.ToInt32(sheet.ChartObjects().Count);
                for (var i = 1; i <= count; i++)
                {
                    object item = sheet.ChartObjects(i);
                    string itemAlt = string.Empty;
                    try { itemAlt = Convert.ToString(((dynamic)item).ShapeRange.AlternativeText) ?? string.Empty; } catch { /* ignore */ }
                    var m = MetadataEnvelope.TryExtract(itemAlt);
                    if (m != null && string.Equals(m.GroupId, meta.GroupId, StringComparison.OrdinalIgnoreCase))
                    {
                        targets.Add(item);
                    }
                }
            }
            catch { /* ignore */ }
        }
        if (targets.Count == 0) targets.Add((object)chartObj);

        var deleted = 0;
        foreach (var t in targets)
        {
            try { ((dynamic)t).Delete(); deleted++; } catch { /* ignore */ }
        }

        // Safely clear recorded aux block if present and distinct from sourceRange
        if (meta.AuxSheet != null && !string.IsNullOrWhiteSpace(meta.AuxRange))
        {
            var sameAsSource = meta.SourceSheet != null &&
                string.Equals(meta.SourceSheet.Name, meta.AuxSheet.Name, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(meta.SourceRange.Replace("$", ""), meta.AuxRange.Replace("$", ""), StringComparison.OrdinalIgnoreCase);
            if (!sameAsSource)
            {
                dynamic? auxSheet = FindSheetByName(wb, meta.AuxSheet.Name);
                var auxRect = ExcelTransactionalAuxManager.ParseA1Rect(meta.AuxRange);
                if (auxSheet is not null && auxRect.HasValue)
                {
                    try
                    {
                        var r = auxRect.Value;
                        auxSheet.Range[auxSheet.Cells[r.StartRow, r.StartCol], auxSheet.Cells[r.EndRow, r.EndCol]].Clear();
                    }
                    catch { /* ignore */ }
                }
            }
        }

        return new EngineActionResult
        {
            Success = true,
            Message = deleted > 1
                ? $"已安全删除整组图表（共 {deleted} 张）并清理对应辅助数据区。"
                : "已安全删除当前墨语图表并清理对应辅助数据区。"
        };
    }

    /// <summary>
    /// M3 Safe Cleanup: Clears a managed RangeVisual (Waffle) defined name `_InkCraft_Range_*` and its 10x10 cells.
    /// </summary>
    public static EngineActionResult ClearRangeVisual(dynamic wb, string rangeName)
    {
        if (string.IsNullOrWhiteSpace(rangeName) || !rangeName.StartsWith("_InkCraft_Range_", StringComparison.OrdinalIgnoreCase))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = "仅允许清除墨语受控区域微图（_InkCraft_Range_*）。" };
        }

        try
        {
            var count = Convert.ToInt32(wb.Names.Count);
            for (var i = 1; i <= count; i++)
            {
                dynamic nm = wb.Names.Item(i);
                if (!string.Equals(Convert.ToString(nm.Name), rangeName, StringComparison.OrdinalIgnoreCase)) continue;
                try
                {
                    dynamic rng = nm.RefersToRange;
                    try { rng.FormatConditions.Delete(); } catch { /* ignore */ }
                    rng.Clear();
                }
                catch { /* ignore if sheet was removed */ }
                nm.Delete();
                return new EngineActionResult { Success = true, Message = $"已安全清除区域微图（{rangeName}）及其条件格式与命名区域。" };
            }
        }
        catch (Exception ex)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.AuxWriteFailed, Message = $"清除区域微图失败：{ex.Message}" };
        }

        return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = $"未找到命名区域「{rangeName}」。" };
    }
}
