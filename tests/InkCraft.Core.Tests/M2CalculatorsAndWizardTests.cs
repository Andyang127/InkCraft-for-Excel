using System;
using System.IO;
using System.Linq;
using InkCraft.Core.Charts;
using InkCraft.Core.Wizard;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Tests;

[TestClass]
public class M2CalculatorsAndWizardTests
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

    [TestMethod]
    public void SlopeAndStepCalculators_MatchSharedFixtures()
    {
        var json = JObject.Parse(File.ReadAllText(Path.Combine(FindRepoRoot(), "shared", "test-cases", "m2-derived.json")));

        foreach (var tc in (JArray)json["slopeCases"]!)
        {
            var id = tc["id"]!.ToString();
            var items = ((JArray)tc["items"]!).Select(x => new SlopeItemInput
            {
                Name = x["name"]!.ToString(),
                StartValue = x["startValue"]!.Value<double>(),
                EndValue = x["endValue"]!.Value<double>()
            }).ToList();

            var res = SlopeCalculator.Calculate(items);
            var exp = (JObject)tc["expected"]!;
            Assert.AreEqual(exp["success"]!.Value<bool>(), res.Success, id);
            if (!res.Success)
            {
                Assert.AreEqual(exp["errorCode"]!.ToString(), res.ErrorCode, id);
                continue;
            }
            var deltas = ((JArray)exp["deltas"]!).Select(v => v.Value<double>()).ToList();
            var dirs = ((JArray)exp["directions"]!).Select(v => v.ToString()).ToList();
            for (var i = 0; i < deltas.Count; i++)
            {
                Assert.AreEqual(deltas[i], res.Value!.Items[i].Delta, 1e-9, id);
                Assert.AreEqual(dirs[i], res.Value!.Items[i].Direction, id);
            }
        }

        foreach (var tc in (JArray)json["stepCases"]!)
        {
            var id = tc["id"]!.ToString();
            var mode = tc["mode"]!.ToString() == "step-before" ? StepMode.StepBefore : StepMode.StepAfter;
            var pts = ((JArray)tc["points"]!).Select(x => new StepPointInput
            {
                X = x["x"]!.Value<double>(),
                Y = x["y"]!.Value<double>()
            }).ToList();

            var res = StepCalculator.Calculate(pts, new StepOptions { Mode = mode });
            var exp = (JObject)tc["expected"]!;
            Assert.AreEqual(exp["success"]!.Value<bool>(), res.Success, id);
            if (!res.Success)
            {
                Assert.AreEqual(exp["errorCode"]!.ToString(), res.ErrorCode, id);
                continue;
            }
            var xs = ((JArray)exp["xs"]!).Select(v => v.Value<double>()).ToList();
            var ys = ((JArray)exp["ys"]!).Select(v => v.Value<double>()).ToList();
            Assert.AreEqual(xs.Count, res.Value!.ExpandedPoints.Count, id);
            for (var i = 0; i < xs.Count; i++)
            {
                Assert.AreEqual(xs[i], res.Value!.ExpandedPoints[i].X, 1e-9, id);
                Assert.AreEqual(ys[i], res.Value!.ExpandedPoints[i].Y, 1e-9, id);
            }
        }
    }

    [TestMethod]
    public void DecisionTreeEngine_LoadsAll7GoalsAndRecommendsChartsWithHints()
    {
        var goals = DecisionTreeEngine.GetGoals();
        Assert.AreEqual(7, goals.Count);
        var kpi = goals.First(g => g.Id == "kpi_quality");
        Assert.AreEqual(3, kpi.Branches.Count);
        var recs = DecisionTreeEngine.Recommend("kpi_quality", 1);
        Assert.IsTrue(recs.Any(r => r.Key == "bullet" && !string.IsNullOrEmpty(r.RequiredColumnsHint)));
    }
}
