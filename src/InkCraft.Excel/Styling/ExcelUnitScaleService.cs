using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;
using InkCraft.Core.Styling;
using InkCraft.Excel.Engine;

namespace InkCraft.Excel.Styling;

public static class ExcelUnitScaleService
{
    private const int XlValue = 2;
    private const int XlPrimary = 1;

    public static EngineActionResult ApplyUnitScale(dynamic wb, dynamic sheet, dynamic chartObj, string unitKey)
    {
        InkCraftMetadata? meta = null;
        try
        {
            var alt = Convert.ToString(chartObj.ShapeRange.AlternativeText) ?? string.Empty;
            meta = MetadataEnvelope.TryExtract(alt);
        }
        catch { /* ignore */ }

        if (meta != null && string.Equals(meta.ObjectModel, "RangeVisual", StringComparison.OrdinalIgnoreCase))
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
                Message = $"单位「{unitKey}」不支持无损自定义格式（中文“万”严禁使用纯格式，请选用 K 或 M）。"
            };
        }

        ExcelStyleRollbackManager.CaptureBeforeMutation(wb, sheet, chartObj);

        dynamic ch = chartObj.Chart;
        try { ch.Axes(XlValue, XlPrimary).TickLabels.NumberFormat = rule.FormatCode; } catch { /* ignore */ }

        var protectedIndices = new HashSet<int>();
        if (meta != null)
        {
            foreach (var r in meta.SeriesRoles)
            {
                if (r.Role is "transparentSpacer" or "thresholdBand" or "referenceLine" or "labelHelper")
                {
                    protectedIndices.Add(r.Index);
                }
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

        return new EngineActionResult
        {
            Success = true,
            Message = $"已无损应用单位减负格式「{rule.Key}」（{rule.FormatCode}），原单元格数值未修改。"
        };
    }
}
