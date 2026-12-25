using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using InkCraft.Core.Export;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class M1ExportPipelineTests
{
    [TestMethod]
    public void ExportGeometry_ComputesExactPixelSizesFor150_300_600DpiAndGroupStitch()
    {
        var p300 = ExportGeometry.CalculatePixelSize(480.0, 300.0, 300);
        Assert.AreEqual(2000, p300.WidthPx);
        Assert.AreEqual(1250, p300.HeightPx);

        var p150 = ExportGeometry.CalculatePixelSize(480.0, 300.0, 150);
        Assert.AreEqual(1000, p150.WidthPx);
        Assert.AreEqual(625, p150.HeightPx);

        var p600 = ExportGeometry.CalculatePixelSize(480.0, 300.0, 600);
        Assert.AreEqual(4000, p600.WidthPx);
        Assert.AreEqual(2500, p600.HeightPx);

        // ChartGroup stitch bounding box (2 charts stacked vertically with 14pt gap)
        var groupBounds = ExportGeometry.ComputeGroupBoundsPt(new[]
        {
            (LeftPt: 100.0, TopPt: 20.0, WidthPt: 480.0, HeightPt: 300.0),
            (LeftPt: 100.0, TopPt: 334.0, WidthPt: 480.0, HeightPt: 195.0)
        });
        Assert.AreEqual(100.0, groupBounds.MinLeftPt, 1e-6);
        Assert.AreEqual(20.0, groupBounds.MinTopPt, 1e-6);
        Assert.AreEqual(480.0, groupBounds.TotalWidthPt, 1e-6);
        Assert.AreEqual(509.0, groupBounds.TotalHeightPt, 1e-6);
    }

    [TestMethod]
    public void EmfRasterizer_ProducesExactPixelPngFromInMemoryMetafile()
    {
        // Create a real in-memory GDI+ Metafile (EMF) and rasterize it at 300 DPI
        byte[] emfBytes;
        using (var tmpBmp = new Bitmap(1, 1))
        using (var refG = Graphics.FromImage(tmpBmp))
        {
            var hdc = refG.GetHdc();
            try
            {
                using var ms = new MemoryStream();
                using (var mf = new Metafile(ms, hdc, new RectangleF(0, 0, 480, 300), MetafileFrameUnit.Point, EmfType.EmfPlusDual))
                using (var g = Graphics.FromImage(mf))
                {
                    g.Clear(Color.White);
                    using var pen = new Pen(Color.FromArgb(0x1F, 0x77, 0xB4), 2f);
                    g.DrawRectangle(pen, 10, 10, 460, 280);
                }
                emfBytes = ms.ToArray();
            }
            finally
            {
                refG.ReleaseHdc(hdc);
            }
        }

        Assert.IsTrue(emfBytes.Length > 80, "In-memory EMF should have valid header bytes");

        var pngBytes = EmfRasterizer.RasterizeEmfToPngBytes(emfBytes, widthPt: 480.0, heightPt: 300.0, dpi: 300, transparentBackground: false);
        Assert.IsTrue(pngBytes.Length > 100);
        // PNG magic header 89 50 4E 47
        Assert.AreEqual(0x89, pngBytes[0]);
        Assert.AreEqual(0x50, pngBytes[1]);
        Assert.AreEqual(0x4E, pngBytes[2]);
        Assert.AreEqual(0x47, pngBytes[3]);

        using var outMs = new MemoryStream(pngBytes);
        using var img = Image.FromStream(outMs);
        Assert.AreEqual(2000, img.Width);
        Assert.AreEqual(1250, img.Height);
    }
}
