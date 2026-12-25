using InkCraft.Core.Host;
using InkCraft.Core.Native;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class M2NativeEnhancementTests
{
    [TestMethod]
    public void YAxisZeroing_EnforcesGuardsAndFourSignBranches()
    {
        // Rejects 3D, 100%-stacked, and log-scale axes with IC-E006
        var r3d = NativeEnhancementRules.EvaluateYAxisZeroing(54, false, new[] { 10.0, 20.0 }); // xl3DColumnClustered
        Assert.IsFalse(r3d.Allowed);
        Assert.AreEqual(ErrorCodes.UnsupportedObjectType, r3d.ErrorCode);

        var r100 = NativeEnhancementRules.EvaluateYAxisZeroing(53, false, new[] { 10.0, 20.0 }); // xlColumnStacked100
        Assert.IsFalse(r100.Allowed);
        Assert.AreEqual(ErrorCodes.UnsupportedObjectType, r100.ErrorCode);

        var rLog = NativeEnhancementRules.EvaluateYAxisZeroing(51, true, new[] { 10.0, 20.0 });
        Assert.IsFalse(rLog.Allowed);
        Assert.AreEqual(ErrorCodes.UnsupportedObjectType, rLog.ErrorCode);

        // 4 sign branches on 2D clustered column (51)
        var pos = NativeEnhancementRules.EvaluateYAxisZeroing(51, false, new[] { 12.0, 45.0, 80.0 });
        Assert.IsTrue(pos.Allowed);
        Assert.AreEqual(YAxisZeroAction.SetMinimumZero, pos.Action);

        var neg = NativeEnhancementRules.EvaluateYAxisZeroing(51, false, new[] { -50.0, -10.0 });
        Assert.IsTrue(neg.Allowed);
        Assert.AreEqual(YAxisZeroAction.SetMaximumZero, neg.Action);

        var mixed = NativeEnhancementRules.EvaluateYAxisZeroing(51, false, new[] { -15.0, 25.0 });
        Assert.IsTrue(mixed.Allowed);
        Assert.AreEqual(YAxisZeroAction.SkipMixedSign, mixed.Action);

        var zero = NativeEnhancementRules.EvaluateYAxisZeroing(51, false, new[] { 0.0, 0.0 });
        Assert.IsTrue(zero.Allowed);
        Assert.AreEqual(YAxisZeroAction.SkipAllZero, zero.Action);
    }

    [TestMethod]
    public void BarReverse_Enforces2DBarGuardAndNegativeLowLabelPosition()
    {
        var colReject = NativeEnhancementRules.EvaluateBarReverse(51, new[] { 10.0, 20.0 });
        Assert.IsFalse(colReject.Allowed);
        Assert.AreEqual(ErrorCodes.UnsupportedObjectType, colReject.ErrorCode);

        var bar3dReject = NativeEnhancementRules.EvaluateBarReverse(60, new[] { 10.0, 20.0 });
        Assert.IsFalse(bar3dReject.Allowed);
        Assert.AreEqual(ErrorCodes.UnsupportedObjectType, bar3dReject.ErrorCode);

        var posBar = NativeEnhancementRules.EvaluateBarReverse(57, new[] { 10.0, 20.0 });
        Assert.IsTrue(posBar.Allowed);
        Assert.IsTrue(posBar.ReversePlotOrder);
        Assert.IsFalse(posBar.SetCategoryTickLabelLow);

        var negBar = NativeEnhancementRules.EvaluateBarReverse(57, new[] { -10.0, 20.0 });
        Assert.IsTrue(negBar.Allowed);
        Assert.IsTrue(negBar.ReversePlotOrder);
        Assert.IsTrue(negBar.SetCategoryTickLabelLow);
    }

    [TestMethod]
    public void TrendlineAndErrorBar_EnforceChartTypeMatrixAndDomainChecks()
    {
        // Stacked 2D chart rejects Trendline (IC-E006) but ALLOWS Error Bar
        var stackedTrend = NativeEnhancementRules.EvaluateTrendline(52, TrendlineKind.Linear, new[] { 1.0, 2.0 }, new[] { 10.0, 20.0 });
        Assert.IsFalse(stackedTrend.Allowed);
        Assert.AreEqual(ErrorCodes.UnsupportedObjectType, stackedTrend.ErrorCode);

        var stackedErr = NativeEnhancementRules.EvaluateErrorBar(52);
        Assert.IsTrue(stackedErr.Allowed);

        // Domain checks (IC-E011): Log X<=0, Exp Y<=0, Power X<=0 or Y<=0
        var logBad = NativeEnhancementRules.EvaluateTrendline(4, TrendlineKind.Logarithmic, new[] { 0.0, 1.0, 2.0 }, new[] { 5.0, 8.0, 12.0 });
        Assert.IsFalse(logBad.Allowed);
        Assert.AreEqual(ErrorCodes.InsufficientSampleOrStat, logBad.ErrorCode);

        var expBad = NativeEnhancementRules.EvaluateTrendline(4, TrendlineKind.Exponential, new[] { 1.0, 2.0, 3.0 }, new[] { 5.0, 0.0, 12.0 });
        Assert.IsFalse(expBad.Allowed);
        Assert.AreEqual(ErrorCodes.InsufficientSampleOrStat, expBad.ErrorCode);

        var powBad = NativeEnhancementRules.EvaluateTrendline(-4169, TrendlineKind.Power, new[] { -1.0, 2.0 }, new[] { 3.0, 4.0 });
        Assert.IsFalse(powBad.Allowed);
        Assert.AreEqual(ErrorCodes.InsufficientSampleOrStat, powBad.ErrorCode);

        var powOk = NativeEnhancementRules.EvaluateTrendline(-4169, TrendlineKind.Power, new[] { 1.0, 2.0 }, new[] { 3.0, 4.0 });
        Assert.IsTrue(powOk.Allowed);
    }
}
