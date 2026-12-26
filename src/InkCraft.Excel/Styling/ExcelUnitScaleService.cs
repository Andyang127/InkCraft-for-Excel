using System;
using System.Collections.Generic;
using InkCraft.Core.Dynamic;
using InkCraft.Core.Formula;
using InkCraft.Core.Host;
using InkCraft.Core.Layout;
using InkCraft.Core.Metadata;
using InkCraft.Core.Styling;
using InkCraft.Excel.Engine;
using InkCraft.Excel.Metadata;
using InkCraft.Excel.Poc2;

namespace InkCraft.Excel.Styling;

public static class ExcelUnitScaleService
{
    private const int XlValue = 2;
    private const int XlCategory = 1;
    private const int XlPrimary = 1;
    private const int XlColumnClustered = 51;
    private const int XlColumns = 2;

    public static EngineActionResult ApplyUnitScale(dynamic wb, dynamic sheet, dynamic chartObj, string unitKey)
    {
        return ApplyUnitScaleToGroup(wb, sheet, new List<object> { (object)chartObj }, unitKey);
    }

    /// <summary>
    /// §5.4 Group-aware lossless unit scaling (K / M). Captures group rollback snapshot before mutating.
    /// </summary>
    public static EngineActionResult ApplyUnitScaleToGroup(dynamic wb, dynamic sheet, IReadOnlyList<object> targets, string unitKey)
    {
        if (targets == null || targets.Count == 0)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = "请先选中嵌入式图表。" };
        }

        dynamic firstCo = targets[0];
        InkCraftMetadata? firstMeta = ExcelMetadataPersistence.TryReadMetadata((object)wb, (object)firstCo);
        if (firstMeta != null && string.Equals(firstMeta.ObjectModel, "RangeVisual", StringComparison.OrdinalIgnoreCase))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.UnsupportedObjectType, Message = "区域微图（华夫饼）不支持数字单位减负。" };
        }

        var rule = NumberFormatCatalog.GetFormat(unitKey);
        if (rule == null || !string.Equals(rule.Mode, "customNumberFormat", StringComparison.OrdinalIgnoreCase) || string.IsNullOrEmpty(rule.FormatCode))
        {
            return new EngineActionResult
            {
                Success = false,
                ErrorCode = ErrorCodes.UnsupportedObjectType,
                Message = $"单位「{unitKey}」不支持无损自定义格式（中文“万”严禁使用纯格式，请使用“万（缩放辅助列复制新图）”选项）。"
            };
        }

        ExcelStyleRollbackManager.CaptureBeforeMutation(wb, sheet, firstCo);

        foreach (var obj in targets)
        {
            dynamic chartObj = obj;
            InkCraftMetadata? meta = ExcelMetadataPersistence.TryReadMetadata((object)wb, (object)chartObj);
            dynamic ch = chartObj.Chart;
            try { ch.Axes(XlValue, XlPrimary).TickLabels.NumberFormat = rule.FormatCode; } catch { /* ignore */ }

            var protectedIndices = new HashSet<int>();
            if (meta != null)
            {
                foreach (var r in meta.SeriesRoles)
                {
                    if (r.Role is "transparentSpacer" or "thresholdBand" or "referenceLine" or "labelHelper")
                        protectedIndices.Add(r.Index);
                }
            }

            var count = 0;
            try { count = Convert.ToInt32(ch.SeriesCollection().Count); } catch { /* ignore */ }
            for (var i = 1; i <= count; i++)
            {
                if (protectedIndices.Contains(i)) continue;
                try
                {
                    dynamic s = ch.SeriesCollection(i);
                    if (Convert.ToBoolean(s.HasDataLabels))
                    {
                        s.DataLabels.NumberFormat = rule.FormatCode;
                    }
                }
                catch { /* ignore */ }
            }
        }

        return new EngineActionResult
        {
            Success = true,
            Message = targets.Count > 1
                ? $"已为整组图表（共 {targets.Count} 张）无损应用量级格式「{rule.Key}」（{rule.FormatCode}），原单元格数值未修改。"
                : $"已无损应用单位减负格式「{rule.Key}」（{rule.FormatCode}），原单元格数值未修改。"
        };
    }

    /// <summary>
    /// §5.4 Rule 5 Chinese "万" unit safe workflow:
    /// Never uses lossy custom number format; creates a /10000 scaled helper range in _InkCraft_Data
    /// and inserts a clean new chart copy annotated with "（单位：万）", leaving original data &amp; chart untouched.
    /// </summary>
    public static EngineActionResult CreateWanScaledChartCopy(dynamic wb, dynamic sheet, dynamic chartObj, string themeId = "fluent_modern")
    {
        InkCraftMetadata? meta = ExcelMetadataPersistence.TryReadMetadata((object)wb, (object)chartObj);
        if (meta != null && string.Equals(meta.ObjectModel, "RangeVisual", StringComparison.OrdinalIgnoreCase))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.UnsupportedObjectType, Message = "区域微图（华夫饼）不支持中文“万”缩放复制。" };
        }

        try
        {
            dynamic ch = chartObj.Chart;
            var seriesCount = Convert.ToInt32(ch.SeriesCollection().Count);
            if (seriesCount < 1)
            {
                return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.EmptyOrInvalidSelection, Message = "当前图表无有效数据系列。" };
            }

            dynamic s1 = ch.SeriesCollection(1);
            var xVals = To1DList((object?)s1.XValues);
            var yVals = To1DList((object?)s1.Values);
            var n = Math.Max(xVals.Count, yVals.Count);
            if (n < 1)
            {
                return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.EmptyOrInvalidSelection, Message = "无法读取图表系列数值用于“万”单位缩放。" };
            }

            var id = $"IC_WAN_{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}";
            var auxSheet = ExcelAuxAreaWriter.GetOrCreateSheet(wb, "_InkCraft_Data");
            var seed = new object[n + 1, 2];
            seed[0, 0] = "类别";
            string sName = "数值（万）";
            try { var sn = Convert.ToString(s1.Name); if (!string.IsNullOrWhiteSpace(sn)) sName = $"{sn}（万）"; } catch { /* ignore */ }
            seed[0, 1] = sName;
            for (var r = 0; r < n; r++)
            {
                seed[r + 1, 0] = r < xVals.Count ? (xVals[r] ?? $"项{r + 1}") : $"项{r + 1}";
                var num = r < yVals.Count && double.TryParse(Convert.ToString(yVals[r]), out var d) ? d / 10000.0 : 0.0;
                seed[r + 1, 1] = Math.Round(num, 4);
            }

            var aux = ExcelAuxAreaWriter.AllocateAndWrite(auxSheet, 1, 1, seed, "wan_scaled", "缩放辅助列(/10000)", id, shiftDown: true);

            // If original chart has a live InkCraft source range, write live =Ref/10000 formulas instead of static numbers!
            if (meta?.SourceSheet != null && !string.IsNullOrWhiteSpace(meta.SourceRange))
            {
                var rect = ExcelTransactionalAuxManager.ParseA1Rect(meta.SourceRange);
                if (rect.HasValue && rect.Value.Cols >= 2 && rect.Value.Rows - 1 == n)
                {
                    var quoted = SheetNameEscaper.EscapeSheetName(meta.SourceSheet.Name);
                    var colCat = DynamicInteractionRules.ColumnIndexToLetter(rect.Value.StartCol);
                    var colVal = DynamicInteractionRules.ColumnIndexToLetter(rect.Value.StartCol + 1);
                    var fMat = new object[n, 2];
                    for (var r = 0; r < n; r++)
                    {
                        var rowNum = rect.Value.StartRow + 1 + r;
                        fMat[r, 0] = $"={quoted}!{colCat}{rowNum}";
                        fMat[r, 1] = $"=IF(ISNUMBER({quoted}!{colVal}{rowNum}),{quoted}!{colVal}{rowNum}/10000,NA())";
                    }
                    auxSheet.Range[auxSheet.Cells[aux.StartRow + 1, aux.StartCol], auxSheet.Cells[aux.StartRow + n, aux.StartCol + 1]].Formula = fMat;
                }
            }

            var left = Convert.ToDouble(chartObj.Left) + Convert.ToDouble(chartObj.Width) + 18.0;
            var top = Convert.ToDouble(chartObj.Top);
            var width = Convert.ToDouble(chartObj.Width);
            var height = Convert.ToDouble(chartObj.Height);
            dynamic newCo = sheet.ChartObjects().Add(left, top, width, height);
            dynamic newCh = newCo.Chart;
            newCh.ChartType = XlColumnClustered;
            try { newCh.ChartType = Convert.ToInt32(ch.ChartType); } catch { /* keep column */ }
            dynamic dataRng = auxSheet.Range[auxSheet.Cells[aux.StartRow, aux.StartCol], auxSheet.Cells[aux.StartRow + n, aux.StartCol + 1]];
            newCh.SetSourceData(dataRng, XlColumns);

            var origTitle = "指标统计";
            try { if (Convert.ToBoolean(ch.HasTitle)) origTitle = Convert.ToString(ch.ChartTitle.Text) ?? origTitle; } catch { /* ignore */ }
            var titleWithUnit = origTitle.Contains("万") ? origTitle : $"{origTitle}（单位：万）";
            ExcelChartThemeStyler.ApplyBaseStyle(newCh, titleWithUnit, 13.5f, showLegend: false);
            ExcelChartThemeStyler.StyleAxis(newCh, XlCategory, XlPrimary, showMajorGridlines: false, showAxisLine: true);
            ExcelChartThemeStyler.StyleAxis(newCh, XlValue, XlPrimary, showMajorGridlines: true, showAxisLine: false, axisTitle: "单位：万");
            try
            {
                var theme = ThemeRegistry.GetTheme(themeId);
                newCh.SeriesCollection(1).Format.Fill.ForeColor.RGB = theme.SeriesRgb[0];
                newCh.Axes(XlValue, XlPrimary).TickLabels.NumberFormat = "0.0";
                ExcelChartThemeStyler.StyleDataLabels(newCh.SeriesCollection(1), position: 2);
            }
            catch { /* ignore */ }

            ExcelAuxAreaWriter.AttachMetadata(
                newCo, id, "Chart", "wan_scaled",
                meta?.SourceSheet?.Name ?? Convert.ToString(sheet.Name) ?? "Sheet1",
                meta?.SourceRange ?? string.Empty,
                aux, "liveFormula",
                new List<SeriesRoleEntry> { new() { Index = 1, Role = "primary" } });

            return new EngineActionResult
            {
                Success = true,
                Message = "已在 _InkCraft_Data 生成 /10000 缩放辅助列并复制新图（单位：万），原数据与原图表保持零修改。"
            };
        }
        catch (Exception ex)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.AuxWriteFailed, Message = $"生成“万”单位缩放副本失败：{ex.Message}" };
        }
    }

    private static List<object?> To1DList(object? raw)
    {
        var list = new List<object?>();
        if (raw is Array arr)
        {
            foreach (var item in arr) list.Add(item);
        }
        else if (raw != null)
        {
            list.Add(raw);
        }
        return list;
    }
}
