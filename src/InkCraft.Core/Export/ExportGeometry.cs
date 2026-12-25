using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.IO;

namespace InkCraft.Core.Export;

public readonly struct ExportPixelSize
{
    public ExportPixelSize(int widthPx, int heightPx)
    {
        WidthPx = widthPx;
        HeightPx = heightPx;
    }
    public int WidthPx { get; }
    public int HeightPx { get; }
}

public readonly struct GroupBoundsPt
{
    public GroupBoundsPt(double minLeftPt, double minTopPt, double totalWidthPt, double totalHeightPt)
    {
        MinLeftPt = minLeftPt;
        MinTopPt = minTopPt;
        TotalWidthPt = totalWidthPt;
        TotalHeightPt = totalHeightPt;
    }
    public double MinLeftPt { get; }
    public double MinTopPt { get; }
    public double TotalWidthPt { get; }
    public double TotalHeightPt { get; }
}

public static class ExportGeometry
{
    public const double PointsPerInch = 72.0;

    public const int MaxSupportedDpi = 1200;

    public static ExportPixelSize CalculatePixelSize(double widthPt, double heightPt, int dpi)
    {
        var safeDpi = dpi <= 0 ? 300 : Math.Min(dpi, MaxSupportedDpi);
        var w = Math.Max(1, (int)Math.Round(widthPt * safeDpi / PointsPerInch, MidpointRounding.AwayFromZero));
        var h = Math.Max(1, (int)Math.Round(heightPt * safeDpi / PointsPerInch, MidpointRounding.AwayFromZero));
        return new ExportPixelSize(w, h);
    }

    public static GroupBoundsPt ComputeGroupBoundsPt(
        IReadOnlyList<(double LeftPt, double TopPt, double WidthPt, double HeightPt)> items)
    {
        if (items == null || items.Count == 0) return new GroupBoundsPt(0, 0, 480, 300);
        double minL = double.PositiveInfinity;
        double minT = double.PositiveInfinity;
        double maxR = double.NegativeInfinity;
        double maxB = double.NegativeInfinity;

        foreach (var it in items)
        {
            if (it.LeftPt < minL) minL = it.LeftPt;
            if (it.TopPt < minT) minT = it.TopPt;
            if (it.LeftPt + it.WidthPt > maxR) maxR = it.LeftPt + it.WidthPt;
            if (it.TopPt + it.HeightPt > maxB) maxB = it.TopPt + it.HeightPt;
        }
        return new GroupBoundsPt(minL, minT, Math.Max(1.0, maxR - minL), Math.Max(1.0, maxB - minT));
    }
}

public static class EmfRasterizer
{
    public static byte[] RasterizeEmfToPngBytes(
        byte[] emfBytes,
        double widthPt,
        double heightPt,
        int dpi = 300,
        bool transparentBackground = false)
    {
        if (emfBytes == null || emfBytes.Length < 40)
        {
            throw new ArgumentException("EMF byte payload is empty or invalid.", nameof(emfBytes));
        }

        var px = ExportGeometry.CalculatePixelSize(widthPt, heightPt, dpi);
        using var inMs = new MemoryStream(emfBytes, writable: false);
        using var metafile = new Metafile(inMs);
        using var bmp = new Bitmap(px.WidthPx, px.HeightPx, PixelFormat.Format32bppArgb);
        bmp.SetResolution(dpi, dpi);

        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(transparentBackground ? Color.Transparent : Color.White);
            g.CompositingQuality = CompositingQuality.HighQuality;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.DrawImage(metafile, new Rectangle(0, 0, px.WidthPx, px.HeightPx));
        }

        using var outMs = new MemoryStream();
        bmp.Save(outMs, ImageFormat.Png);
        return outMs.ToArray();
    }

    public static byte[] StitchEmfsToPngBytes(
        IReadOnlyList<(byte[] EmfBytes, double LeftPt, double TopPt, double WidthPt, double HeightPt)> items,
        int dpi = 300,
        bool transparentBackground = false)
    {
        var rects = new List<(double, double, double, double)>(items.Count);
        foreach (var it in items) rects.Add((it.LeftPt, it.TopPt, it.WidthPt, it.HeightPt));
        var bounds = ExportGeometry.ComputeGroupBoundsPt(rects);
        var canvasPx = ExportGeometry.CalculatePixelSize(bounds.TotalWidthPt, bounds.TotalHeightPt, dpi);

        using var bmp = new Bitmap(canvasPx.WidthPx, canvasPx.HeightPx, PixelFormat.Format32bppArgb);
        bmp.SetResolution(dpi, dpi);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(transparentBackground ? Color.Transparent : Color.White);
            g.CompositingQuality = CompositingQuality.HighQuality;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;

            var scale = dpi / ExportGeometry.PointsPerInch;
            foreach (var it in items)
            {
                using var ms = new MemoryStream(it.EmfBytes, writable: false);
                using var mf = new Metafile(ms);
                var x = (int)Math.Round((it.LeftPt - bounds.MinLeftPt) * scale, MidpointRounding.AwayFromZero);
                var y = (int)Math.Round((it.TopPt - bounds.MinTopPt) * scale, MidpointRounding.AwayFromZero);
                var w = Math.Max(1, (int)Math.Round(it.WidthPt * scale, MidpointRounding.AwayFromZero));
                var h = Math.Max(1, (int)Math.Round(it.HeightPt * scale, MidpointRounding.AwayFromZero));
                g.DrawImage(mf, new Rectangle(x, y, w, h));
            }
        }

        using var outMs = new MemoryStream();
        bmp.Save(outMs, ImageFormat.Png);
        return outMs.ToArray();
    }
}
