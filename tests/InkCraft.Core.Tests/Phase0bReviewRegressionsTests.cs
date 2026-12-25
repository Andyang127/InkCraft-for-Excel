using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using InkCraft.Core.Charts;
using InkCraft.Core.Host;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class Phase0bReviewRegressionsTests
{
    private static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null && !File.Exists(Path.Combine(dir.FullName, "InkCraft.sln")))
        {
            dir = dir.Parent;
        }
        Assert.IsNotNull(dir, "Repository root not found");
        return dir!.FullName;
    }

    [TestMethod]
    public void Histogram_TinyBinWidth_ReturnsErrorInsteadOfIntOverflow()
    {
        var res = HistogramCalculator.Calculate(
            new double[] { 0, 10, 20, 30, 100 },
            new HistogramOptions { Mode = HistogramBinMode.BinWidth, BinWidth = 1e-15 });

        Assert.IsFalse(res.Success);
        Assert.AreEqual(ErrorCodes.InvalidNumericOrDomainValue, res.ErrorCode);
    }

    [TestMethod]
    public void Histogram_ConstantDataWithInvalidBinWidth_ReturnsError()
    {
        var res = HistogramCalculator.Calculate(
            new double[] { 5, 5, 5, 5 },
            new HistogramOptions { Mode = HistogramBinMode.BinWidth, BinWidth = -1 });

        Assert.IsFalse(res.Success);
        Assert.AreEqual(ErrorCodes.InvalidNumericOrDomainValue, res.ErrorCode);
    }

    [TestMethod]
    public void Histogram_SmallScaleData_ProducesDistinctLabels()
    {
        var res = HistogramCalculator.Calculate(
            new double[] { 0.001, 0.002, 0.003, 0.004, 0.005 },
            new HistogramOptions { Mode = HistogramBinMode.BinCount, BinCount = 4 });

        Assert.IsTrue(res.Success);
        var distinctLabels = res.Value!.Bins.Select(b => b.Label).Distinct().Count();
        Assert.AreEqual(4, distinctLabels, "Small-scale histogram bin labels must not collapse to [0, 0]");
    }

    [TestMethod]
    public void Boxplot_NoOutliers_OmitsDanglingOutlierRole()
    {
        var res = BoxplotCalculator.Calculate(
            new[] { new BoxplotGroupInput { Name = "Clean", Values = new double[] { 10, 12, 14, 16, 18 } } });

        Assert.IsTrue(res.Success);
        Assert.AreEqual(4, res.SeriesRoles.Count);
        Assert.IsFalse(res.SeriesRoles.Any(r => r.Role == "outlier"));
    }

    [TestMethod]
    public void Boxplot_NegativeQ1_EmitsBoundaryWarning()
    {
        var res = BoxplotCalculator.Calculate(
            new[] { new BoxplotGroupInput { Name = "Neg", Values = new double[] { -20, -10, -5, 0, 5 } } });

        Assert.IsTrue(res.Success);
        Assert.IsTrue(res.Warnings.Any(w => w.Code == ErrorCodes.BoundaryDegradationWarning));
    }

    [TestMethod]
    public void Panel_ConstantYValues_PadsAxisBoundsStrictlyAndWarns()
    {
        var res = PanelLayoutCalculator.Calculate(
            new double[] { 1, 2, 3 },
            new[]
            {
                new PanelSeriesInput { Name = "A", Values = new double[] { 10, 10, 10 } },
                new PanelSeriesInput { Name = "B", Values = new double[] { 10, 10, 10 } }
            });

        Assert.IsTrue(res.Success);
        Assert.IsTrue(res.Value!.YMin < res.Value.YMax, "Degenerate constant Y panel must pad YMin < YMax");
        Assert.IsTrue(res.Warnings.Any(w => w.Code == ErrorCodes.BoundaryDegradationWarning));
    }

    [TestMethod]
    public void BenchmarkWorkbook_OoxmlAudit_PassesRose360BulletFixedValDumbbellXOnlyAndNoAbsPath()
    {
        var path = Path.Combine(FindRepoRoot(), "tests", "fixtures", "InkCraft_Benchmark.xlsx");
        Assert.IsTrue(File.Exists(path), "InkCraft_Benchmark.xlsx must exist");

        using var zip = ZipFile.OpenRead(path);
        XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";

        // 1. No local absPath privacy leak in xl/workbook.xml
        var wbXml = ReadEntryText(zip, "xl/workbook.xml");
        Assert.IsFalse(wbXml.Contains("absPath"), "xl/workbook.xml must not leak local filesystem absPath");

        // 2. Dumbbell (chart3.xml): ONLY 1 errBars with errDir='x', noEndCap='1', and hidden numeric Y axis
        var chart3 = XDocument.Parse(ReadEntryText(zip, "xl/charts/chart3.xml"));
        var errBars3 = chart3.Descendants(c + "errBars").ToList();
        Assert.AreEqual(1, errBars3.Count, "Dumbbell must have exactly 1 errBars (X only, no bogus Y error bar)");
        Assert.AreEqual("x", errBars3[0].Element(c + "errDir")?.Attribute("val")?.Value);
        Assert.AreEqual("1", errBars3[0].Element(c + "noEndCap")?.Attribute("val")?.Value, "Dumbbell connector must use xlNoCap");
        var yAxes3 = chart3.Descendants(c + "valAx").Where(ax => ax.Element(c + "axPos")?.Attribute("val")?.Value == "l").ToList();
        Assert.IsTrue(yAxes3.Any(ax => ax.Element(c + "tickLblPos")?.Attribute("val")?.Value == "none"), "Dumbbell must hide numeric Y axis tick labels");

        // 3. Bullet (chart6.xml): Target ErrorBar uses fixedVal (xlErrorBarTypeFixedValue = 1), not percentage
        var chart6 = XDocument.Parse(ReadEntryText(zip, "xl/charts/chart6.xml"));
        var errBars6 = chart6.Descendants(c + "errBars").ToList();
        Assert.AreEqual(1, errBars6.Count);
        Assert.AreEqual("fixedVal", errBars6[0].Element(c + "errValType")?.Attribute("val")?.Value);

        // 4. Rose (chart8.xml): 4 series, each with single-cell <c:tx> formula, ptCount == 360, and hidden radial tick numbers
        var chart8 = XDocument.Parse(ReadEntryText(zip, "xl/charts/chart8.xml"));
        var roseSeries = chart8.Descendants(c + "radarChart").Descendants(c + "ser").ToList();
        Assert.AreEqual(4, roseSeries.Count, "Rose must have 4 sector series");
        foreach (var ser in roseSeries)
        {
            var txFormula = ser.Element(c + "tx")?.Descendants(c + "f").FirstOrDefault()?.Value ?? string.Empty;
            Assert.IsFalse(txFormula.Contains(":"), $"Rose series tx must be a single cell, got: {txFormula}");
            var ptCount = ser.Element(c + "val")?.Descendants(c + "ptCount").FirstOrDefault()?.Attribute("val")?.Value;
            Assert.AreEqual("360", ptCount, "Rose series must plot all 360 vertices");
        }
        Assert.IsTrue(
            chart8.Descendants(c + "valAx").Any(ax => ax.Element(c + "tickLblPos")?.Attribute("val")?.Value == "none"),
            "Rose chart must hide distracting radial tick numbers");

        // 5. All 12 charts enforce publication typography ('微软雅黑')
        for (var i = 1; i <= 12; i++)
        {
            var xml = ReadEntryText(zip, $"xl/charts/chart{i}.xml");
            Assert.IsTrue(xml.Contains("微软雅黑"), $"chart{i}.xml must apply 微软雅黑 publication typography");
        }

        // 6. Live L2 formulas emitted in PoC-3 Dumbbell & PoC-8 Bullet worksheets
        var allSheetXml = string.Join("\n", zip.Entries
            .Where(e => e.FullName.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase) && e.FullName.EndsWith(".xml"))
            .Select(e => ReadEntryText(zip, e.FullName)));
        Assert.IsTrue(allSheetXml.Contains("MAX(0,"), "Live L2 MAX(0,...) formulas must exist in benchmark workbook");
        Assert.IsTrue(allSheetXml.Contains("COUNTIFS("), "Live L2 COUNTIFS formulas must exist in benchmark workbook");
    }

    private static string ReadEntryText(ZipArchive zip, string entryPath)
    {
        var entry = zip.GetEntry(entryPath);
        Assert.IsNotNull(entry, $"Missing OOXML entry: {entryPath}");
        using var reader = new StreamReader(entry!.Open());
        return reader.ReadToEnd();
    }
}
