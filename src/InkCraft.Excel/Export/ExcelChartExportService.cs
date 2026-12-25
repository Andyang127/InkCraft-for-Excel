using System;
using System.Collections.Generic;
using System.IO;
using InkCraft.Core.Export;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Excel.Export;

public enum ExportImageFormat
{
    Png,
    Emf
}

public enum GroupExportMode
{
    StitchedSingleImage,
    BatchToFolder
}

public sealed class ChartExportOptions
{
    public string OutputPath { get; set; } = string.Empty;
    public ExportImageFormat Format { get; set; } = ExportImageFormat.Png;
    public int Dpi { get; set; } = 300;
    public bool TransparentBackground { get; set; }
    public GroupExportMode GroupMode { get; set; } = GroupExportMode.StitchedSingleImage;
}

public sealed class ChartExportResult
{
    public bool Success { get; set; }
    public string? ErrorCode { get; set; }
    public string Message { get; set; } = string.Empty;
    public List<string> WrittenFiles { get; } = new();
    public int WidthPx { get; set; }
    public int HeightPx { get; set; }
    public int EffectiveDpi { get; set; }
}

public static class ExcelChartExportService
{
    public static ChartExportResult ExportSelectedChart(dynamic sheet, dynamic chartObj, ChartExportOptions options)
    {
        if (chartObj == null)
        {
            return new ChartExportResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = "请先选中需要导出的图表。" };
        }

        if (string.IsNullOrWhiteSpace(options.OutputPath))
        {
            return new ChartExportResult { Success = false, ErrorCode = ErrorCodes.EmptyOrInvalidSelection, Message = "导出路径为空。" };
        }

        InkCraftMetadata? meta = null;
        try
        {
            var alt = Convert.ToString(chartObj.ShapeRange.AlternativeText) ?? string.Empty;
            meta = MetadataEnvelope.TryExtract(alt);
        }
        catch { /* ignore */ }

        try
        {
            var dir = Path.GetDirectoryName(options.OutputPath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

            // ChartGroup export (e.g. Panel or SPC I+MR)
            if (meta != null && !string.IsNullOrWhiteSpace(meta.GroupId))
            {
                var members = CollectGroupMembers((object)sheet, meta.GroupId!);
                if (members.Count > 1)
                {
                    return ExportGroup(members, options);
                }
            }

            // Single chart export: NEVER mutate chartObj.Width or chartObj.Height!
            var widthPt = Convert.ToDouble(chartObj.Width);
            var heightPt = Convert.ToDouble(chartObj.Height);
            var emfBytes = Win32EmfClipboardExporter.CaptureChartObjectEmf(chartObj);

            if (options.Format == ExportImageFormat.Emf)
            {
                File.WriteAllBytes(options.OutputPath, emfBytes);
                var res = new ChartExportResult
                {
                    Success = true,
                    EffectiveDpi = options.Dpi,
                    Message = $"已导出无损矢量 EMF：{options.OutputPath}"
                };
                res.WrittenFiles.Add(options.OutputPath);
                return res;
            }

            var pngBytes = EmfRasterizer.RasterizeEmfToPngBytes(emfBytes, widthPt, heightPt, options.Dpi, options.TransparentBackground);
            var px = ExportGeometry.CalculatePixelSize(widthPt, heightPt, options.Dpi);
            File.WriteAllBytes(options.OutputPath, pngBytes);
            var pngRes = new ChartExportResult
            {
                Success = true,
                WidthPx = px.WidthPx,
                HeightPx = px.HeightPx,
                EffectiveDpi = options.Dpi,
                Message = $"已导出 {options.Dpi} DPI 高清 PNG（{px.WidthPx}×{px.HeightPx} px）：{options.OutputPath}"
            };
            pngRes.WrittenFiles.Add(options.OutputPath);
            return pngRes;
        }
        catch (Exception ex)
        {
            return new ChartExportResult { Success = false, ErrorCode = ErrorCodes.HostCapabilityUnsupported, Message = $"导出失败：{ex.Message}" };
        }
    }

    public static ChartExportResult ExportRangeVisual(dynamic rangeObj, ChartExportOptions options)
    {
        if (rangeObj == null)
        {
            return new ChartExportResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = "请先选中需要导出的区域微图。" };
        }

        if (string.IsNullOrWhiteSpace(options.OutputPath))
        {
            return new ChartExportResult { Success = false, ErrorCode = ErrorCodes.EmptyOrInvalidSelection, Message = "导出路径为空。" };
        }

        try
        {
            var dir = Path.GetDirectoryName(options.OutputPath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

            var widthPt = Convert.ToDouble(rangeObj.Width);
            var heightPt = Convert.ToDouble(rangeObj.Height);
            var emfBytes = Win32EmfClipboardExporter.CaptureRangeEmf(rangeObj);

            if (options.Format == ExportImageFormat.Emf)
            {
                File.WriteAllBytes(options.OutputPath, emfBytes);
                var r = new ChartExportResult { Success = true, EffectiveDpi = options.Dpi, Message = $"已导出区域矢量 EMF：{options.OutputPath}" };
                r.WrittenFiles.Add(options.OutputPath);
                return r;
            }

            var pngBytes = EmfRasterizer.RasterizeEmfToPngBytes(emfBytes, widthPt, heightPt, options.Dpi, options.TransparentBackground);
            var px = ExportGeometry.CalculatePixelSize(widthPt, heightPt, options.Dpi);
            File.WriteAllBytes(options.OutputPath, pngBytes);
            var res = new ChartExportResult
            {
                Success = true,
                WidthPx = px.WidthPx,
                HeightPx = px.HeightPx,
                EffectiveDpi = options.Dpi,
                Message = $"已导出区域 {options.Dpi} DPI PNG（{px.WidthPx}×{px.HeightPx} px）：{options.OutputPath}"
            };
            res.WrittenFiles.Add(options.OutputPath);
            return res;
        }
        catch (Exception ex)
        {
            return new ChartExportResult { Success = false, ErrorCode = ErrorCodes.HostCapabilityUnsupported, Message = $"区域导出失败：{ex.Message}" };
        }
    }

    private static ChartExportResult ExportGroup(List<object> members, ChartExportOptions options)
    {
        if (options.GroupMode == GroupExportMode.BatchToFolder || options.Format == ExportImageFormat.Emf)
        {
            var dir = Path.GetDirectoryName(options.OutputPath) ?? Environment.CurrentDirectory;
            var stem = Path.GetFileNameWithoutExtension(options.OutputPath);
            var ext = options.Format == ExportImageFormat.Emf ? ".emf" : ".png";
            var res = new ChartExportResult { Success = true, EffectiveDpi = options.Dpi };

            for (var i = 0; i < members.Count; i++)
            {
                dynamic m = members[i];
                var emf = Win32EmfClipboardExporter.CaptureChartObjectEmf(m);
                var file = Path.Combine(dir, $"{stem}_{i + 1:00}{ext}");
                if (options.Format == ExportImageFormat.Emf)
                {
                    File.WriteAllBytes(file, emf);
                }
                else
                {
                    var png = EmfRasterizer.RasterizeEmfToPngBytes(emf, Convert.ToDouble(m.Width), Convert.ToDouble(m.Height), options.Dpi, options.TransparentBackground);
                    File.WriteAllBytes(file, png);
                }
                res.WrittenFiles.Add(file);
            }
            res.Message = $"已批量导出图表组共 {res.WrittenFiles.Count} 个文件。";
            return res;
        }

        var captured = new List<(byte[] EmfBytes, double LeftPt, double TopPt, double WidthPt, double HeightPt)>();
        foreach (var mObj in members)
        {
            dynamic m = mObj;
            captured.Add((
                Win32EmfClipboardExporter.CaptureChartObjectEmf(m),
                Convert.ToDouble(m.Left),
                Convert.ToDouble(m.Top),
                Convert.ToDouble(m.Width),
                Convert.ToDouble(m.Height)));
        }

        var stitched = EmfRasterizer.StitchEmfsToPngBytes(captured, options.Dpi, options.TransparentBackground);
        File.WriteAllBytes(options.OutputPath, stitched);
        var rects = captured.ConvertAll(c => (c.LeftPt, c.TopPt, c.WidthPt, c.HeightPt));
        var bounds = ExportGeometry.ComputeGroupBoundsPt(rects);
        var px = ExportGeometry.CalculatePixelSize(bounds.TotalWidthPt, bounds.TotalHeightPt, options.Dpi);
        var outRes = new ChartExportResult
        {
            Success = true,
            WidthPx = px.WidthPx,
            HeightPx = px.HeightPx,
            EffectiveDpi = options.Dpi,
            Message = $"已将 {members.Count} 张组图按原布局拼接导出为 {options.Dpi} DPI PNG（{px.WidthPx}×{px.HeightPx} px）。"
        };
        outRes.WrittenFiles.Add(options.OutputPath);
        return outRes;
    }

    private static List<object> CollectGroupMembers(object sheetObj, string groupId)
    {
        dynamic sheet = sheetObj;
        var list = new List<object>();
        try
        {
            var count = Convert.ToInt32(sheet.ChartObjects().Count);
            for (var i = 1; i <= count; i++)
            {
                object co = sheet.ChartObjects(i);
                dynamic d = co;
                string alt = Convert.ToString(d.ShapeRange.AlternativeText) ?? string.Empty;
                var m = MetadataEnvelope.TryExtract(alt);
                if (m != null && string.Equals(m.GroupId, groupId, StringComparison.OrdinalIgnoreCase))
                {
                    list.Add(co);
                }
            }
        }
        catch { /* ignore */ }
        return list;
    }
}
