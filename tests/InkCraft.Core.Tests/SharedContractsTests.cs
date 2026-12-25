using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Tests;

[TestClass]
public class SharedContractsTests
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
        throw new DirectoryNotFoundException("Could not locate repository root containing InkCraft.sln and shared/.");
    }

    [TestMethod]
    public void ThemesJson_ContainsThreeThemesAndExactDefaultColors()
    {
        var path = Path.Combine(FindRepoRoot(), "shared", "rules", "themes.json");
        var root = JObject.Parse(File.ReadAllText(path));

        var themes = (JArray)root["themes"]!;
        Assert.AreEqual(3, themes.Count);

        var defaultTheme = themes.First(t => (string)t["id"]! == "fluent_modern");
        CollectionAssert.AreEqual(
            new[] { "#2B88D8", "#E5874F" },
            defaultTheme["accent"]!.Select(x => (string)x!).ToArray());

        var gauge = root["semantic"]!["gauge"]!;
        Assert.AreEqual(3, ((JArray)gauge["bands3"]!).Count);
        Assert.AreEqual(5, ((JArray)gauge["bands5"]!).Count);
    }

    [TestMethod]
    public void RibbonConfig_HasSixPlainTextFourCharGroupsAndNoEmoji()
    {
        var path = Path.Combine(FindRepoRoot(), "shared", "rules", "ribbon-config.json");
        var root = JObject.Parse(File.ReadAllText(path));

        Assert.AreEqual("墨语", (string)root["tabLabel"]!);
        Assert.IsNotNull(root["excludedControlIds"]);

        var groups = (JArray)root["groups"]!;
        Assert.AreEqual(6, groups.Count);
        foreach (var g in groups)
        {
            var label = (string)g["label"]!;
            Assert.IsTrue(label.Length >= 4 && label.Length <= 5, $"Group label '{label}' must be 4-5 chars.");
            Assert.IsFalse(label.Any(char.IsSurrogate), $"Group label '{label}' must not contain emoji.");
        }
    }

    [TestMethod]
    public void NumberFormats_DefinesKAndMAndForbidsPureCustomWan()
    {
        var path = Path.Combine(FindRepoRoot(), "shared", "rules", "number-formats.json");
        var root = JObject.Parse(File.ReadAllText(path));

        Assert.AreEqual("0.0,\"K\"", (string)root["formats"]!["K"]!["formatCode"]!);
        Assert.AreEqual("0.0,,\"M\"", (string)root["formats"]!["M"]!["formatCode"]!);
        Assert.AreEqual("scaledHelperColumn", (string)root["formats"]!["wan"]!["mode"]!);
        Assert.AreEqual(JTokenType.Null, root["formats"]!["wan"]!["formatCode"]!.Type);
    }

    [TestMethod]
    public void DecisionTree_CoversAll14HighOrderCharts()
    {
        var path = Path.Combine(FindRepoRoot(), "shared", "decision-tree", "decision-tree.json");
        var root = JObject.Parse(File.ReadAllText(path));

        var keys = new HashSet<string>(
            root["goals"]!
                .SelectMany(g => g["branches"]!)
                .SelectMany(b => b["charts"]!)
                .Select(c => (string)c["key"]!));

        var required14 = new[]
        {
            "gantt", "dumbbell", "tornado", "quadrant", "lollipop",
            "slope", "step", "bullet", "gauge", "mekko",
            "waffle", "rose", "panel", "spc"
        };

        foreach (var k in required14)
        {
            Assert.IsTrue(keys.Contains(k), $"Decision tree missing high-order chart '{k}'.");
        }
    }

    [TestMethod]
    public void ExcelRibbonXml_IsValidCustomUi2009AndUsesOnlyVerifiedExcelImageMso()
    {
        var path = Path.Combine(FindRepoRoot(), "src", "InkCraft.Excel", "Ribbon", "Ribbon.xml");
        var doc = System.Xml.Linq.XDocument.Load(path);
        var ns = (System.Xml.Linq.XNamespace)"http://schemas.microsoft.com/office/2009/07/customui";
        Assert.AreEqual(ns + "customUI", doc.Root!.Name);

        var verifiedExcelIcons = new HashSet<string>(StringComparer.Ordinal)
        {
            "ReviewTrackChanges", "DataRefreshAll", "FindDialog", "Info",
            "TableInsert", "ChartEditDataSource", "PropertySheet", "ControlProperties"
        };

        foreach (var el in doc.Descendants())
        {
            var imgAttr = el.Attribute("imageMso");
            if (imgAttr != null)
            {
                Assert.IsTrue(
                    verifiedExcelIcons.Contains(imgAttr.Value),
                    $"Unverified or non-Excel imageMso '{imgAttr.Value}' on <{el.Name.LocalName} id='{el.Attribute("id")?.Value}'>.");
            }
        }
    }

    [TestMethod]
    public void SharedTestCases_AllEightBenchmarkFilesExistAndParseCleanly()
    {
        var dir = Path.Combine(FindRepoRoot(), "shared", "test-cases");
        var required = new[]
        {
            "histogram.json", "boxplot.json", "gauge.json", "bullet.json",
            "mekko.json", "rose.json", "waffle.json", "panel.json"
        };

        foreach (var file in required)
        {
            var full = Path.Combine(dir, file);
            Assert.IsTrue(File.Exists(full), $"Missing shared benchmark fixture: {file}");
            var obj = JObject.Parse(File.ReadAllText(full));
            Assert.AreEqual(1, (int)obj["schemaVersion"]!, $"{file} must declare schemaVersion: 1.");
            var cases = (JArray)obj["cases"]!;
            Assert.IsTrue(cases.Count >= 3, $"{file} must contain at least 3 benchmark cases.");
        }
    }
}
