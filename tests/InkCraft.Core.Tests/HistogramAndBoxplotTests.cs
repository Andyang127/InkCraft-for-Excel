using System;
using System.IO;
using System.Linq;
using InkCraft.Core.Charts;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Tests;

[TestClass]
public class HistogramAndBoxplotTests
{
    private const double Tol = 1e-9;

    private static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "InkCraft.sln"))) return dir.FullName;
            dir = dir.Parent;
        }
        throw new DirectoryNotFoundException("Repo root not found.");
    }

    [TestMethod]
    public void HistogramCalculator_MatchesAllSharedBenchmarkCases_AndEmitsCountIfsNotFrequency()
    {
        var root = JObject.Parse(File.ReadAllText(Path.Combine(FindRepoRoot(), "shared", "test-cases", "histogram.json")));
        foreach (var c in (JArray)root["cases"]!)
        {
            var name = (string)c["name"]!;
            var values = c["values"]!.Select(v => (double)v).ToArray();
            var optsToken = c["options"]!;
            var options = new HistogramOptions
            {
                Mode = (string)optsToken["mode"]! switch
                {
                    "binCount" => HistogramBinMode.BinCount,
                    "binWidth" => HistogramBinMode.BinWidth,
                    _ => HistogramBinMode.AutoScott
                },
                BinCount = optsToken["binCount"]?.Value<int>(),
                BinWidth = optsToken["binWidth"]?.Value<double>(),
                SourceRangeRef = "'Q1 数据'!$A$2:$A$100"
            };

            var res = HistogramCalculator.Calculate(values, options);
            var exp = c["expected"]!;
            var expSuccess = (bool)exp["success"]!;

            Assert.AreEqual(expSuccess, res.Success, $"Case {name}: unexpected success state ({res.ErrorCode}: {res.ErrorMessage})");
            if (!expSuccess)
            {
                Assert.AreEqual((string)exp["errorCode"]!, res.ErrorCode, $"Case {name}");
                continue;
            }

            var plan = res.Value!;
            Assert.AreEqual((int)exp["binCount"]!, plan.Bins.Count, $"Case {name}: binCount");
            if (exp["binWidth"] != null)
            {
                Assert.AreEqual((double)exp["binWidth"]!, plan.BinWidth, Tol, $"Case {name}: binWidth");
            }

            var expCounts = exp["counts"]!.Select(x => (int)x).ToArray();
            CollectionAssert.AreEqual(expCounts, plan.Bins.Select(b => b.Count).ToArray(), $"Case {name}: counts");
            Assert.AreEqual(values.Length, plan.Bins.Sum(b => b.Count), $"Case {name}: total count conservation");

            var expWarnings = exp["warnings"]!.Select(x => (string)x!).ToArray();
            CollectionAssert.AreEqual(expWarnings, res.Warnings.Select(w => w.Code).ToArray(), $"Case {name}: warnings");

            foreach (var bin in plan.Bins)
            {
                Assert.IsTrue(bin.CountIfsFormula.StartsWith("=COUNTIFS(", StringComparison.Ordinal), $"Case {name}: must emit COUNTIFS");
                Assert.IsFalse(bin.CountIfsFormula.Contains("FREQUENCY"), $"Case {name}: must never emit CSE FREQUENCY");
            }
        }
    }

    [TestMethod]
    public void BoxplotCalculator_MatchesAllSharedBenchmarkCases_IncAndExcAndTukeyWhiskers()
    {
        var root = JObject.Parse(File.ReadAllText(Path.Combine(FindRepoRoot(), "shared", "test-cases", "boxplot.json")));
        foreach (var c in (JArray)root["cases"]!)
        {
            var name = (string)c["name"]!;
            var groups = c["groups"]!.Select(g => new BoxplotGroupInput
            {
                Name = (string)g["name"]!,
                Values = g["values"]!.Select(v => (double)v).ToArray()
            }).ToArray();

            var mode = (string)c["options"]!["quartileMode"]! == "EXC"
                ? QuartileMode.Exclusive
                : QuartileMode.Inclusive;

            var res = BoxplotCalculator.Calculate(groups, new BoxplotOptions { QuartileMode = mode });
            var exp = c["expected"]!;
            var expSuccess = (bool)exp["success"]!;

            Assert.AreEqual(expSuccess, res.Success, $"Case {name}");
            if (!expSuccess)
            {
                Assert.AreEqual((string)exp["errorCode"]!, res.ErrorCode, $"Case {name}");
                continue;
            }

            var expGroups = (JArray)exp["groups"]!;
            Assert.AreEqual(expGroups.Count, res.Value!.Groups.Count, $"Case {name}");
            for (var i = 0; i < expGroups.Count; i++)
            {
                var eg = expGroups[i];
                var ag = res.Value.Groups[i];
                Assert.AreEqual((string)eg["name"]!, ag.Name, $"Case {name}");
                Assert.AreEqual((double)eg["q1"]!, ag.Q1, Tol, $"Case {name}: Q1");
                Assert.AreEqual((double)eg["median"]!, ag.Median, Tol, $"Case {name}: Median");
                Assert.AreEqual((double)eg["q3"]!, ag.Q3, Tol, $"Case {name}: Q3");
                Assert.AreEqual((double)eg["mean"]!, ag.Mean, Tol, $"Case {name}: Mean");
                Assert.AreEqual((double)eg["whiskerLow"]!, ag.WhiskerLow, Tol, $"Case {name}: WhiskerLow");
                Assert.AreEqual((double)eg["whiskerHigh"]!, ag.WhiskerHigh, Tol, $"Case {name}: WhiskerHigh");

                var expOutliers = eg["outliers"]!.Select(x => (double)x).ToArray();
                Assert.AreEqual(expOutliers.Length, ag.Outliers.Count, $"Case {name}: Outliers count");
                for (var j = 0; j < expOutliers.Length; j++)
                {
                    Assert.AreEqual(expOutliers[j], ag.Outliers[j], Tol, $"Case {name}: Outlier[{j}]");
                }
            }
        }
    }
}
