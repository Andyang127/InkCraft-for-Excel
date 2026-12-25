using System;
using System.IO;
using System.Linq;
using InkCraft.Core.Charts;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Tests;

[TestClass]
public class M1DerivedCalculatorsTests
{
    private static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null && !File.Exists(Path.Combine(dir.FullName, "InkCraft.sln")))
        {
            dir = dir.Parent;
        }
        Assert.IsNotNull(dir);
        return dir!.FullName;
    }

    private static JObject LoadFixture() =>
        JObject.Parse(File.ReadAllText(Path.Combine(FindRepoRoot(), "shared", "test-cases", "m1-derived.json")));

    [TestMethod]
    public void GanttCalculator_MatchesSharedFixtures()
    {
        foreach (var tc in (JArray)LoadFixture()["ganttCases"]!)
        {
            var id = tc["id"]!.ToString();
            var tasks = ((JArray)tc["tasks"]!).Select(x => new GanttTaskInput
            {
                Name = x["name"]!.ToString(),
                StartSerial = x["startSerial"]!.Value<double>(),
                DurationDays = x["durationDays"]?.Value<double>(),
                EndSerial = x["endSerial"]?.Value<double>()
            }).ToList();

            var res = GanttCalculator.Calculate(tasks);
            var exp = (JObject)tc["expected"]!;
            Assert.AreEqual(exp["success"]!.Value<bool>(), res.Success, id);
            if (!res.Success)
            {
                Assert.AreEqual(exp["errorCode"]!.ToString(), res.ErrorCode, id);
                continue;
            }

            var plan = res.Value!;
            Assert.AreEqual(exp["minStartSerial"]!.Value<double>(), plan.MinStartSerial, 1e-9, id);
            Assert.AreEqual(exp["maxEndSerial"]!.Value<double>(), plan.MaxEndSerial, 1e-9, id);
            var expDur = ((JArray)exp["durations"]!).Select(v => v.Value<double>()).ToList();
            var expOff = ((JArray)exp["offsets"]!).Select(v => v.Value<double>()).ToList();
            for (var i = 0; i < expDur.Count; i++)
            {
                Assert.AreEqual(expDur[i], plan.Tasks[i].DurationDays, 1e-9, $"{id}[{i}] dur");
                Assert.AreEqual(expOff[i], plan.Tasks[i].OffsetFromMin, 1e-9, $"{id}[{i}] off");
            }
            Assert.IsTrue(res.SeriesRoles.Any(r => r.Role == "transparentSpacer"), id);
        }
    }

    [TestMethod]
    public void DumbbellCalculator_MatchesSharedFixtures()
    {
        foreach (var tc in (JArray)LoadFixture()["dumbbellCases"]!)
        {
            var id = tc["id"]!.ToString();
            var items = ((JArray)tc["items"]!).Select(x => new DumbbellItemInput
            {
                Name = x["name"]!.ToString(),
                PreValue = x["pre"]!.Value<double>(),
                PostValue = x["post"]!.Value<double>()
            }).ToList();

            var res = DumbbellCalculator.Calculate(items);
            var exp = (JObject)tc["expected"]!;
            Assert.AreEqual(exp["success"]!.Value<bool>(), res.Success, id);
            var plan = res.Value!;
            var pos = ((JArray)exp["posDeltas"]!).Select(v => v.Value<double>()).ToList();
            var neg = ((JArray)exp["negDeltas"]!).Select(v => v.Value<double>()).ToList();
            for (var i = 0; i < pos.Count; i++)
            {
                Assert.AreEqual(pos[i], plan.Items[i].PositiveDelta, 1e-9, id);
                Assert.AreEqual(neg[i], plan.Items[i].NegativeDelta, 1e-9, id);
            }
            Assert.IsTrue(plan.LabelAnchorX <= exp["labelAnchorX"]!.Value<double>() + 25.0, id);
            Assert.IsTrue(res.SeriesRoles.Any(r => r.Role == "labelHelper"), id);
        }
    }

    [TestMethod]
    public void TornadoCalculator_MatchesSharedFixtures()
    {
        foreach (var tc in (JArray)LoadFixture()["tornadoCases"]!)
        {
            var id = tc["id"]!.ToString();
            var items = ((JArray)tc["items"]!).Select(x => new TornadoItemInput
            {
                Category = x["category"]!.ToString(),
                LeftValue = x["leftValue"]!.Value<double>(),
                RightValue = x["rightValue"]!.Value<double>()
            }).ToList();

            var res = TornadoCalculator.Calculate(items);
            var exp = (JObject)tc["expected"]!;
            Assert.AreEqual(exp["success"]!.Value<bool>(), res.Success, id);
            if (!res.Success)
            {
                Assert.AreEqual(exp["errorCode"]!.ToString(), res.ErrorCode, id);
                continue;
            }
            var plan = res.Value!;
            Assert.AreEqual(exp["maxAbs"]!.Value<double>(), plan.MaxAbsValue, 1e-9, id);
            var expLeft = ((JArray)exp["leftNegated"]!).Select(v => v.Value<double>()).ToList();
            var expRight = ((JArray)exp["rightValues"]!).Select(v => v.Value<double>()).ToList();
            for (var i = 0; i < expLeft.Count; i++)
            {
                Assert.AreEqual(expLeft[i], plan.Items[i].LeftNegated, 1e-9, id);
                Assert.AreEqual(expRight[i], plan.Items[i].RightValue, 1e-9, id);
            }
        }
    }

    [TestMethod]
    public void QuadrantAndLollipopCalculators_MatchSharedFixtures()
    {
        var fixture = LoadFixture();
        foreach (var tc in (JArray)fixture["quadrantCases"]!)
        {
            var id = tc["id"]!.ToString();
            var mode = tc["crosshairMode"]!.ToString() == "median" ? QuadrantCrosshairMode.Median : QuadrantCrosshairMode.Mean;
            var items = ((JArray)tc["items"]!).Select(x => new QuadrantPointInput
            {
                Label = x["label"]!.ToString(),
                X = x["x"]!.Value<double>(),
                Y = x["y"]!.Value<double>()
            }).ToList();

            var res = QuadrantCalculator.Calculate(items, new QuadrantOptions { CrosshairMode = mode });
            var exp = (JObject)tc["expected"]!;
            Assert.IsTrue(res.Success, id);
            Assert.AreEqual(exp["xCross"]!.Value<double>(), res.Value!.XCross, 1e-9, id);
            Assert.AreEqual(exp["yCross"]!.Value<double>(), res.Value!.YCross, 1e-9, id);
            if (exp["quadrants"] != null)
            {
                CollectionAssert.AreEqual(
                    ((JArray)exp["quadrants"]!).Select(v => v.Value<int>()).ToList(),
                    res.Value!.Points.Select(p => p.Quadrant).ToList(),
                    id);
            }
            Assert.IsTrue(res.SeriesRoles.Any(r => r.Role == "referenceLine"), id);
        }

        foreach (var tc in (JArray)fixture["lollipopCases"]!)
        {
            var id = tc["id"]!.ToString();
            var items = ((JArray)tc["items"]!).Select(x => new LollipopItemInput
            {
                Category = x["category"]!.ToString(),
                Value = x["value"]!.Value<double>()
            }).ToList();

            var res = LollipopCalculator.Calculate(items);
            var exp = (JObject)tc["expected"]!;
            Assert.IsTrue(res.Success, id);
            var expMinus = ((JArray)exp["minusStems"]!).Select(v => v.Value<double>()).ToList();
            var expPlus = ((JArray)exp["plusStems"]!).Select(v => v.Value<double>()).ToList();
            for (var i = 0; i < expMinus.Count; i++)
            {
                Assert.AreEqual(expMinus[i], res.Value!.Items[i].MinusStemError, 1e-9, id);
                Assert.AreEqual(expPlus[i], res.Value!.Items[i].PlusStemError, 1e-9, id);
            }
            Assert.IsTrue(res.SeriesRoles.Any(r => r.Role == "labelHelper"), id);
        }
    }
}
