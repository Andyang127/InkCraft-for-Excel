using System.Collections.Generic;
using InkCraft.Core.Install;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class ExcelOpenRegistryPlannerTests
{
    [TestMethod]
    public void PlanRegister_PreservesExistingFormulaUdfInOpen_AndAddsInkCraftAtOpen1()
    {
        var existing = new Dictionary<string, string>
        {
            ["OPEN"] = "/A \"FormulaUDF.UDF\""
        };
        var target = @"C:\Users\张三\AppData\Local\InkCraft\InkCraft-AddIn64.xll";

        var plan = ExcelOpenRegistryPlanner.PlanRegister(existing, target);

        Assert.IsFalse(plan.ValuesToSet.ContainsKey("OPEN"), "Existing OPEN must not be overwritten.");
        Assert.AreEqual($"\"{target}\"", plan.ValuesToSet["OPEN1"]);
        Assert.AreEqual(0, plan.KeysToDelete.Count);
        CollectionAssert.Contains(plan.RollbackKeysToDelete, "OPEN1");
        Assert.AreEqual(0, plan.RollbackValuesToRestore.Count);
    }

    [TestMethod]
    public void PlanRegister_ReplacesExistingInkCraftPath_IdempotentlyWithoutDuplicating()
    {
        var existing = new Dictionary<string, string>
        {
            ["OPEN"] = "/R \"D:\\Other\\Keep.xll\"",
            ["OPEN1"] = "\"c:\\users\\张三\\appdata\\local\\inkcraft\\inkcraft-addin64.xll\""
        };
        var target = @"C:\Users\张三\AppData\Local\InkCraft\InkCraft-AddIn64.xll";

        var plan = ExcelOpenRegistryPlanner.PlanRegister(existing, target);

        Assert.IsFalse(plan.ValuesToSet.ContainsKey("OPEN2"));
        Assert.AreEqual($"\"{target}\"", plan.ValuesToSet["OPEN1"]);
        Assert.AreEqual(existing["OPEN1"], plan.RollbackValuesToRestore["OPEN1"]);
    }

    [TestMethod]
    public void PlanUnregister_RemovesExactNormalizedPathAndCompactsWithoutOpen0()
    {
        var existing = new Dictionary<string, string>
        {
            ["OPEN"] = "/A \"FormulaUDF.UDF\"",
            ["OPEN1"] = "\"C:\\Users\\张三\\AppData\\Local\\InkCraft\\InkCraft-AddIn64.xll\"",
            ["OPEN2"] = "/R \"D:\\Other\\OtherInkCraftLike.xll\""
        };
        var target = @"C:\Users\张三\AppData\Local\InkCraft\InkCraft-AddIn64.xll";

        var plan = ExcelOpenRegistryPlanner.PlanUnregister(existing, target);

        Assert.IsTrue(plan.MatchedAny);
        Assert.IsFalse(plan.ValuesToSet.ContainsKey("OPEN0"));
        Assert.IsFalse(plan.ValuesToSet.ContainsKey("OPEN"));
        Assert.AreEqual("/R \"D:\\Other\\OtherInkCraftLike.xll\"", plan.ValuesToSet["OPEN1"]);
        CollectionAssert.AreEqual(new[] { "OPEN2" }, new List<string>(plan.KeysToDelete));
        Assert.AreEqual(existing["OPEN1"], plan.RollbackValuesToRestore["OPEN1"]);
        Assert.AreEqual(existing["OPEN2"], plan.RollbackValuesToRestore["OPEN2"]);
    }

    [TestMethod]
    public void PlanUnregister_DoesNotMatchSubstringOrUnrelatedAddIns()
    {
        var existing = new Dictionary<string, string>
        {
            ["OPEN"] = "/R \"D:\\Other\\OtherInkCraftLike.xll\""
        };
        var target = @"C:\Users\张三\AppData\Local\InkCraft\InkCraft-AddIn64.xll";

        var plan = ExcelOpenRegistryPlanner.PlanUnregister(existing, target);

        Assert.IsFalse(plan.MatchedAny);
        Assert.AreEqual(0, plan.ValuesToSet.Count);
        Assert.AreEqual(0, plan.KeysToDelete.Count);
    }
}
