using System;
using System.IO;
using System.Linq;
using InkCraft.Core.Charts;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Tests;

[TestClass]
public class DerivedChartsCalculatorTests
{
    private const double Tol = 1e-9;

    private static JObject LoadFixture(string fileName)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "InkCraft.sln")))
            {
                return JObject.Parse(File.ReadAllText(Path.Combine(dir.FullName, "shared", "test-cases", fileName)));
            }
            dir = dir.Parent;
        }
        throw new DirectoryNotFoundException("Repo root not found.");
    }

    [TestMethod]
    public void GaugeCalculator_MatchesAllSharedBenchmarkCases()
    {
        foreach (var c in (JArray)LoadFixture("gauge.json")["cases"]!)
        {
            var name = (string)c["name"]!;
            var inp = c["input"]!;
            var res = GaugeCalculator.Calculate(new GaugeInput
            {
                Current = (double)inp["current"]!,
                Min = (double)inp["min"]!,
                Max = (double)inp["max"]!,
                Thresholds = inp["thresholds"]!.Select(x => (double)x).ToArray(),
                PointerWidth = (double)inp["pointerWidth"]!
            });
            var exp = c["expected"]!;
            Assert.AreEqual((bool)exp["success"]!, res.Success, name);
            if (!(bool)exp["success"]!)
            {
                Assert.AreEqual((string)exp["errorCode"]!, res.ErrorCode, name);
                continue;
            }

            var v = res.Value!;
            Assert.AreEqual((double)exp["clampedPct"]!, v.ClampedPct, Tol, name);
            Assert.AreEqual(200.0, v.PointerSlices.Sum(), Tol, $"{name}: pointer pie sum must be 200");
            Assert.AreEqual(200.0, v.DonutSlices.Sum(), Tol, $"{name}: donut sum must be 200");
            var expPtr = exp["pointerSlices"]!.Select(x => (double)x).ToArray();
            for (var i = 0; i < 3; i++) Assert.AreEqual(expPtr[i], v.PointerSlices[i], Tol, $"{name}: ptr[{i}]");

            if (exp["donutSlices"] != null)
            {
                var expDonut = exp["donutSlices"]!.Select(x => (double)x).ToArray();
                Assert.AreEqual(expDonut.Length, v.DonutSlices.Count, name);
                for (var i = 0; i < expDonut.Length; i++) Assert.AreEqual(expDonut[i], v.DonutSlices[i], Tol, $"{name}: donut[{i}]");
            }
            if (exp["displayValue"] != null) Assert.AreEqual((double)exp["displayValue"]!, v.DisplayValue, Tol, name);
            CollectionAssert.AreEqual(exp["warnings"]!.Select(x => (string)x!).ToArray(), res.Warnings.Select(w => w.Code).ToArray(), name);
        }
    }

    [TestMethod]
    public void BulletCalculator_MatchesAllSharedBenchmarkCases()
    {
        foreach (var c in (JArray)LoadFixture("bullet.json")["cases"]!)
        {
            var name = (string)c["name"]!;
            var items = c["items"]!.Select(i => new BulletItemInput
            {
                Name = (string)i["name"]!,
                Actual = (double)i["actual"]!,
                Target = (double)i["target"]!,
                Poor = (double)i["poor"]!,
                Medium = (double)i["medium"]!,
                Good = (double)i["good"]!
            }).ToArray();

            var res = BulletCalculator.Calculate(items);
            var exp = c["expected"]!;
            Assert.AreEqual((bool)exp["success"]!, res.Success, name);
            if (!(bool)exp["success"]!)
            {
                Assert.AreEqual((string)exp["errorCode"]!, res.ErrorCode, name);
                continue;
            }

            Assert.AreEqual((double)exp["axisMax"]!, res.Value!.AxisMax, Tol, name);
            var expBands = (JArray)exp["bandWidths"]!;
            for (var i = 0; i < expBands.Count; i++)
            {
                var eb = expBands[i].Select(x => (double)x).ToArray();
                var ab = res.Value.Rows[i];
                Assert.AreEqual(eb[0], ab.Band1Width, Tol, name);
                Assert.AreEqual(eb[1], ab.Band2Width, Tol, name);
                Assert.AreEqual(eb[2], ab.Band3Width, Tol, name);
            }
        }
    }

    [TestMethod]
    public void MekkoCalculator_MatchesAllSharedBenchmarkCases()
    {
        foreach (var c in (JArray)LoadFixture("mekko.json")["cases"]!)
        {
            var name = (string)c["name"]!;
            var items = c["items"]!.Select(i => new MekkoItemInput
            {
                Name = (string)i["name"]!,
                Width = (double)i["width"]!,
                Height = (double)i["height"]!
            }).ToArray();

            var res = MekkoCalculator.Calculate(items);
            var exp = c["expected"]!;
            Assert.AreEqual((bool)exp["success"]!, res.Success, name);
            if (!(bool)exp["success"]!)
            {
                Assert.AreEqual((string)exp["errorCode"]!, res.ErrorCode, name);
                continue;
            }

            var v = res.Value!;
            Assert.AreEqual((int)exp["totalRows"]!, v.MatrixRows.Count, name);
            CollectionAssert.AreEqual(exp["rowAllocations"]!.Select(x => (int)x).ToArray(), v.Categories.Select(x => x.RowCount).ToArray(), name);
            if (exp["activeNames"] != null)
            {
                CollectionAssert.AreEqual(exp["activeNames"]!.Select(x => (string)x!).ToArray(), v.Categories.Select(x => x.Name).ToArray(), name);
            }
            CollectionAssert.AreEqual(exp["warnings"]!.Select(x => (string)x!).ToArray(), res.Warnings.Select(w => w.Code).ToArray(), name);
        }
    }

    [TestMethod]
    public void RoseCalculator_MatchesAllSharedBenchmarkCases()
    {
        foreach (var c in (JArray)LoadFixture("rose.json")["cases"]!)
        {
            var name = (string)c["name"]!;
            var items = c["items"]!.Select(i => new RoseItemInput
            {
                Name = (string)i["name"]!,
                Value = (double)i["value"]!
            }).ToArray();

            var opts = new RoseOptions
            {
                Scaling = (string)c["options"]!["scaling"]! == "radius" ? RoseScalingMode.Radius : RoseScalingMode.Area,
                TotalVertices = (int)c["options"]!["totalVertices"]!
            };

            var res = RoseCalculator.Calculate(items, opts);
            var exp = c["expected"]!;
            Assert.AreEqual((bool)exp["success"]!, res.Success, name);
            if (!(bool)exp["success"]!)
            {
                Assert.AreEqual((string)exp["errorCode"]!, res.ErrorCode, name);
                continue;
            }

            var v = res.Value!;
            Assert.AreEqual((int)exp["totalVertices"]!, v.Vertices.Count, name);
            Assert.AreEqual((int)exp["dividerZeroCount"]!, v.Vertices.Count(p => p.IsSectorDivider && p.Radius == 0.0), name);
            var expRadii = exp["sectorRadii"]!.Select(x => (double)x).ToArray();
            for (var i = 0; i < expRadii.Length; i++) Assert.AreEqual(expRadii[i], v.Sectors[i].Radius, Tol, $"{name}: sector[{i}]");
        }
    }

    [TestMethod]
    public void WaffleCalculator_MatchesAllSharedBenchmarkCases()
    {
        foreach (var c in (JArray)LoadFixture("waffle.json")["cases"]!)
        {
            var name = (string)c["name"]!;
            var res = WaffleCalculator.Calculate((double)c["pct"]!);
            var exp = c["expected"]!;
            Assert.AreEqual((bool)exp["success"]!, res.Success, name);
            if (!(bool)exp["success"]!)
            {
                Assert.AreEqual((string)exp["errorCode"]!, res.ErrorCode, name);
                continue;
            }

            var v = res.Value!;
            Assert.AreEqual((int)exp["highlightCount"]!, v.HighlightCount, name);
            Assert.AreEqual((int)exp["bottomLeftValue"]!, v.Grid[9, 0], name);
            Assert.AreEqual((int)exp["topRightValue"]!, v.Grid[0, 9], name);
        }
    }

    [TestMethod]
    public void PanelLayoutCalculator_MatchesAllSharedBenchmarkCases()
    {
        foreach (var c in (JArray)LoadFixture("panel.json")["cases"]!)
        {
            var name = (string)c["name"]!;
            var xValues = c["xValues"]!.Select(x => (double)x).ToArray();
            var series = c["series"]!.Select(s => new PanelSeriesInput
            {
                Name = (string)s["name"]!,
                Values = s["values"]!.Select(v => (double)v).ToArray()
            }).ToArray();

            var res = PanelLayoutCalculator.Calculate(xValues, series);
            var exp = c["expected"]!;
            Assert.AreEqual((bool)exp["success"]!, res.Success, name);
            if (!(bool)exp["success"]!)
            {
                Assert.AreEqual((string)exp["errorCode"]!, res.ErrorCode, name);
                continue;
            }

            var v = res.Value!;
            Assert.AreEqual((int)exp["gridCols"]!, v.GridCols, name);
            Assert.AreEqual((int)exp["gridRows"]!, v.GridRows, name);
            Assert.AreEqual((double)exp["yMin"]!, v.YMin, Tol, name);
            Assert.AreEqual((double)exp["yMax"]!, v.YMax, Tol, name);
            Assert.AreEqual(series.Length, v.Subplots.Count, name);
        }
    }
}
