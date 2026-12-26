using System;
using System.IO;
using InkCraft.Core.Data;
using InkCraft.Core.Dynamic;
using InkCraft.Core.Host;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Tests;

[TestClass]
public class M3DynamicInteractionTests
{
    private static JObject LoadFixtures()
    {
        var dir = AppContext.BaseDirectory;
        while (dir != null && !File.Exists(Path.Combine(dir, "shared", "test-cases", "m3-dynamic.json")))
        {
            dir = Directory.GetParent(dir)?.FullName;
        }
        Assert.IsNotNull(dir, "Could not locate shared/test-cases/m3-dynamic.json");
        return JObject.Parse(File.ReadAllText(Path.Combine(dir!, "shared", "test-cases", "m3-dynamic.json")));
    }

    [TestMethod]
    public void DynamicName_GeneratesNonVolatileIndexMatchFormulasWithEscapedSheetNames()
    {
        var fixtures = LoadFixtures();
        foreach (var c in fixtures["dynamicNameCases"]!)
        {
            var spec = DynamicInteractionRules.BuildDynamicNameEntry(
                c["sheetName"]!.ToString(),
                c["startRow"]!.Value<int>(),
                c["colIndex"]!.Value<int>(),
                c["isNumeric"]!.Value<bool>(),
                c["id"]!.ToString());

            Assert.AreEqual(c["expectedName"]!.ToString(), spec.DefinedName);
            Assert.AreEqual(c["expectedFormula"]!.ToString(), spec.RefersToFormula);
            Assert.IsFalse(spec.RefersToFormula.Contains("OFFSET("), "Must never use volatile OFFSET");
        }
    }

    [TestMethod]
    public void NaBreak_EligibilityAndMirrorFormulas_MatchSharedFixturesAndExcel2016Warning()
    {
        var fixtures = LoadFixtures();
        foreach (var c in fixtures["naBreakEligibility"]!)
        {
            var elig = DynamicInteractionRules.CheckNaBreakEligibility(
                c["xlChartType"]!.Value<int>(),
                c["is3D"]!.Value<bool>());
            Assert.AreEqual(c["expectedEligible"]!.Value<bool>(), elig.IsEligible, c["label"]!.ToString());
            if (!elig.IsEligible)
            {
                Assert.AreEqual(ErrorCodes.UnsupportedObjectType, elig.ErrorCode);
            }
        }

        foreach (var f in fixtures["naMirrorFormulas"]!)
        {
            var actual = DynamicInteractionRules.BuildNaMirrorFormula(
                f["sourceCellRef"]!.ToString(),
                f["convertErrorsToNa"]!.Value<bool>());
            Assert.AreEqual(f["expected"]!.ToString(), actual);
        }

        // Excel 2016 permanent build (< 10827) triggers IC-W001; Excel 2019+/365 (>= 10827) does not
        Assert.IsTrue(DynamicInteractionRules.NeedsExcel2016NaGapWarning(16, 4266));
        Assert.IsFalse(DynamicInteractionRules.NeedsExcel2016NaGapWarning(16, 17928));
    }

    [TestMethod]
    public void ControlLinkAndBindTable_BuildUniversalIndexMatchAndSanitizedTableNames()
    {
        Assert.AreEqual("InkCraft_Tbl_2026_Q1", DynamicInteractionRules.BuildTableName("2026-Q1!"));
        var plan = DynamicInteractionRules.BuildControlLinkPlan(
            "经营指标",
            new GridRect(1, 1, 5, 4),
            new[] { "月份", "营收", "毛利", "净利" },
            auxSheetName: "_InkCraft_Data",
            auxStartRow: 2,
            auxStartCol: 1);

        Assert.AreEqual(3, plan.MetricNames.Count);
        Assert.AreEqual("营收", plan.DefaultMetric);
        Assert.AreEqual(4, plan.RowValueFormulas.Count);
        StringAssert.Contains(plan.RowValueFormulas[0], "INDEX(");
        StringAssert.Contains(plan.RowValueFormulas[0], "MATCH(");
        StringAssert.Contains(plan.ValidationListFormula, "'经营指标'!$B$1:$D$1");
    }
}
