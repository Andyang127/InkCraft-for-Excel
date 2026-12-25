using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using InkCraft.Core.Charts;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Tests;

[TestClass]
public class M1StatsCalculatorsTests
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
    public void ParetoCalculator_MatchesSharedFixtures()
    {
        var json = JObject.Parse(File.ReadAllText(Path.Combine(FindRepoRoot(), "shared", "test-cases", "pareto.json")));
        foreach (var tc in (JArray)json["cases"]!)
        {
            var id = tc["id"]!.ToString();
            var items = ((JArray)tc["items"]!).Select(x => new ParetoItemInput
            {
                Category = x["category"]!.ToString(),
                Value = x["value"]!.Value<double>()
            }).ToList();

            var res = ParetoCalculator.Calculate(items);
            var exp = (JObject)tc["expected"]!;
            Assert.AreEqual(exp["success"]!.Value<bool>(), res.Success, $"Case {id} success");
            if (!res.Success)
            {
                Assert.AreEqual(exp["errorCode"]!.ToString(), res.ErrorCode, $"Case {id} errorCode");
                continue;
            }

            var plan = res.Value!;
            Assert.AreEqual(exp["total"]!.Value<double>(), plan.Total, 1e-9, $"Case {id} total");
            CollectionAssert.AreEqual(
                ((JArray)exp["categories"]!).Select(t => t.ToString()).ToList(),
                plan.Items.Select(i => i.Category).ToList(),
                $"Case {id} categories");

            var expVals = ((JArray)exp["values"]!).Select(t => t.Value<double>()).ToList();
            var expCum = ((JArray)exp["cumulativeRatios"]!).Select(t => t.Value<double>()).ToList();
            for (var i = 0; i < expVals.Count; i++)
            {
                Assert.AreEqual(expVals[i], plan.Items[i].Value, 1e-9, $"Case {id} val[{i}]");
                Assert.AreEqual(expCum[i], plan.Items[i].CumulativeRatio, 1e-9, $"Case {id} cum[{i}]");
            }
            Assert.IsTrue(res.SeriesRoles.Any(r => r.Role == "referenceLine"), $"Case {id} missing 80% referenceLine role");
        }
    }

    [TestMethod]
    public void SpcCalculator_MatchesSharedFixtures()
    {
        var json = JObject.Parse(File.ReadAllText(Path.Combine(FindRepoRoot(), "shared", "test-cases", "spc.json")));
        foreach (var tc in (JArray)json["cases"]!)
        {
            var id = tc["id"]!.ToString();
            var points = ((JArray)tc["points"]!).Select(x => new SpcPointInput
            {
                Label = x["label"]!.ToString(),
                Value = x["value"]!.Type == JTokenType.Null ? (double?)null : x["value"]!.Value<double>()
            }).ToList();

            var opts = new SpcOptions
            {
                Mode = tc["mode"]!.ToString() == "ThreeSigma" ? SpcMode.ThreeSigma : SpcMode.Imr,
                ClampLclToZero = tc["clampLclToZero"]!.Value<bool>(),
                IncludeMrChart = tc["includeMrChart"]!.Value<bool>()
            };

            var res = SpcCalculator.Calculate(points, opts);
            var exp = (JObject)tc["expected"]!;
            Assert.AreEqual(exp["success"]!.Value<bool>(), res.Success, $"Case {id} success");
            if (!res.Success)
            {
                Assert.AreEqual(exp["errorCode"]!.ToString(), res.ErrorCode, $"Case {id} errorCode");
                continue;
            }

            var plan = res.Value!;
            Assert.AreEqual(exp["validCount"]!.Value<int>(), plan.Points.Count, $"Case {id} validCount");
            Assert.AreEqual(exp["cl"]!.Value<double>(), plan.Cl, 1e-9, $"Case {id} CL");
            Assert.AreEqual(exp["ucl"]!.Value<double>(), plan.Ucl, 1e-9, $"Case {id} UCL");
            Assert.AreEqual(exp["lcl"]!.Value<double>(), plan.Lcl, 1e-9, $"Case {id} LCL");
            if (exp["mrBar"] != null) Assert.AreEqual(exp["mrBar"]!.Value<double>(), plan.MrBar, 1e-9, $"Case {id} MRBar");
            if (exp["uclMr"] != null) Assert.AreEqual(exp["uclMr"]!.Value<double>(), plan.UclMr, 1e-9, $"Case {id} UCL_MR");
            if (exp["outlierIndices"] != null)
            {
                CollectionAssert.AreEqual(
                    ((JArray)exp["outlierIndices"]!).Select(t => t.Value<int>()).ToList(),
                    plan.OutlierIndices,
                    $"Case {id} outliers");
            }
            foreach (var wc in (JArray)exp["warningCodes"]!)
            {
                Assert.IsTrue(res.Warnings.Any(w => w.Code == wc.ToString()), $"Case {id} missing warning {wc}");
            }
            Assert.IsTrue(res.SeriesRoles.Any(r => r.Role == "referenceLine"), $"Case {id} missing referenceLine role");
            Assert.IsTrue(res.SeriesRoles.Any(r => r.Role == "outlier"), $"Case {id} missing outlier role");
        }
    }
}
