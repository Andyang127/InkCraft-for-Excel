using System;
using System.IO;
using System.Linq;
using InkCraft.Core.Schemas;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Tests;

[TestClass]
public class SpecClosureContractsTests
{
    private static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null)
        {
            if (Directory.Exists(Path.Combine(dir.FullName, "shared")) &&
                File.Exists(Path.Combine(dir.FullName, "InkCraft.sln")))
            {
                return dir.FullName;
            }
            dir = dir.Parent;
        }
        throw new DirectoryNotFoundException("Repository root not found.");
    }

    [TestMethod]
    public void ThirdPartyNotices_ExistsAndCoversAllPermissiveDependencies()
    {
        var noticesPath = Path.Combine(FindRepoRoot(), "THIRD-PARTY-NOTICES.txt");
        Assert.IsTrue(File.Exists(noticesPath), "THIRD-PARTY-NOTICES.txt must exist at repo root.");
        var text = File.ReadAllText(noticesPath);
        Assert.IsTrue(text.Contains("Excel-DNA"));
        Assert.IsTrue(text.Contains("Newtonsoft.Json"));
        Assert.IsTrue(text.Contains("Inno Setup"));
        Assert.IsTrue(text.Contains("esbuild"));
        Assert.IsTrue(text.Contains("TypeScript"));
        Assert.IsTrue(text.Contains("Vitest"));
    }

    [TestMethod]
    public void SharedSchemas_CoversAll17ChartsWithValidUiDialect()
    {
        Assert.AreEqual(17, ChartSchemaCatalog.AllChartTypes.Count);
        var validSections = new[] { "mapping", "params", "options" };
        var validControls = new[] { "columnSelect", "number", "radioGroup", "checkbox", "select", "thresholds" };

        foreach (var chartType in ChartSchemaCatalog.AllChartTypes)
        {
            var schema = ChartSchemaCatalog.GetSchema(chartType);
            Assert.IsNotNull(schema);
            Assert.AreEqual(1, schema!.SchemaVersion);
            Assert.IsTrue(schema.Fields.Count >= 1);
            foreach (var f in schema.Fields)
            {
                Assert.IsTrue(validSections.Contains(f.Section), $"{chartType}.{f.Key} invalid x-ui-section: {f.Section}");
                Assert.IsTrue(validControls.Contains(f.Control), $"{chartType}.{f.Key} invalid x-ui-control: {f.Control}");
            }
        }

        // Verify x-ui-exclusiveGroup on histogram & x-ui-visibleWhen on gauge / spc
        var hist = ChartSchemaCatalog.GetSchema("histogram")!;
        Assert.IsTrue(hist.Fields.Any(f => f.ExclusiveGroup == "hist_binning"));
        var gauge = ChartSchemaCatalog.GetSchema("gauge")!;
        Assert.IsTrue(gauge.Fields.Any(f => f.VisibleWhen != null && f.VisibleWhen.Field == "segmentCount"));
    }

    [TestMethod]
    public void AuditRulesAndPerformanceRedline_MatchSpecThresholds()
    {
        var rulesPath = Path.Combine(FindRepoRoot(), "shared", "rules", "audit-rules.json");
        Assert.IsTrue(File.Exists(rulesPath));
        var doc = JObject.Parse(File.ReadAllText(rulesPath));
        Assert.AreEqual(6, ((JArray)doc["rules"]!).Count);

        Assert.IsTrue(ChartSchemaCatalog.IsPlaceholderTitle("图表标题"));
        Assert.IsTrue(ChartSchemaCatalog.IsPlaceholderTitle("Chart Title"));
        Assert.IsFalse(ChartSchemaCatalog.IsPlaceholderTitle("2026年华东区营收增长24%"));
        Assert.AreEqual(10000.0, ChartSchemaCatalog.GetLargeAxisThreshold());
        Assert.AreEqual(3, ChartSchemaCatalog.GetDirectLabelMaxSeries());

        Assert.IsFalse(ChartSchemaCatalog.ExceedsPerformanceRedline(10000, 21, out _));
        Assert.IsTrue(ChartSchemaCatalog.ExceedsPerformanceRedline(10001, 2, out var rowWarn));
        Assert.IsTrue(rowWarn.Contains("10,000"));
        Assert.IsTrue(ChartSchemaCatalog.ExceedsPerformanceRedline(100, 22, out var colWarn));
        Assert.IsTrue(colWarn.Contains("20"));
    }
}
