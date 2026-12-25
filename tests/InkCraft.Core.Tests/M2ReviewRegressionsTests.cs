using InkCraft.Core.Host;
using InkCraft.Core.Native;
using InkCraft.Core.Styling;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class M2ReviewRegressionsTests
{
    [TestMethod]
    public void Important3_NativeRulesRejectXlBubble3DEffectAndChartExTypes()
    {
        // xlBubble3DEffect (87) must be rejected by Y-axis zeroing, Trendline, and ErrorBar with IC-E006
        Assert.AreEqual(ErrorCodes.UnsupportedObjectType, NativeEnhancementRules.EvaluateYAxisZeroing(87, false, new[] { 1.0, 2.0 }).ErrorCode);
        Assert.AreEqual(ErrorCodes.UnsupportedObjectType, NativeEnhancementRules.EvaluateTrendline(87, TrendlineKind.Linear, new[] { 1.0, 2.0 }, new[] { 1.0, 2.0 }).ErrorCode);
        Assert.AreEqual(ErrorCodes.UnsupportedObjectType, NativeEnhancementRules.EvaluateErrorBar(87).ErrorCode);

        // ChartEx value-axis types (118 Histogram, 119 Waterfall, 121 Boxwhisker, 122 Pareto) must reject Trendline & ErrorBar with IC-E006
        foreach (var chartExType in new[] { 118, 119, 121, 122 })
        {
            var tr = NativeEnhancementRules.EvaluateTrendline(chartExType, TrendlineKind.Linear, new[] { 1.0, 2.0 }, new[] { 1.0, 2.0 });
            Assert.IsFalse(tr.Allowed, $"ChartEx {chartExType} must reject trendline");
            Assert.AreEqual(ErrorCodes.UnsupportedObjectType, tr.ErrorCode);

            var eb = NativeEnhancementRules.EvaluateErrorBar(chartExType);
            Assert.IsFalse(eb.Allowed, $"ChartEx {chartExType} must reject error bar");
            Assert.AreEqual(ErrorCodes.UnsupportedObjectType, eb.ErrorCode);
        }
    }

    [TestMethod]
    public void Critical1_ChartStyleSnapshot_CarriesNativeEnhancementRollbackFields()
    {
        var snap = new ChartStyleSnapshot
        {
            ValueAxisMinScale = 12.5,
            ValueAxisMinIsAuto = true,
            ValueAxisMaxScale = 100.0,
            ValueAxisMaxIsAuto = true,
            CategoryReversePlotOrder = false,
            CategoryTickLabelPosition = -4134,
            PrimaryValueAxisLineRgb = 0x112233,
            PrimaryValueAxisTickRgb = 0x112233,
            SecondaryValueAxisLineRgb = 0x445566,
            SecondaryValueAxisTickRgb = 0x445566
        };
        snap.Series.Add(new SeriesStyleSnapshot { Index = 1, TrendlineCount = 0, HasErrorBars = false });

        Assert.AreEqual(12.5, snap.ValueAxisMinScale);
        Assert.AreEqual(true, snap.ValueAxisMinIsAuto);
        Assert.AreEqual(false, snap.CategoryReversePlotOrder);
        Assert.AreEqual(0x445566, snap.SecondaryValueAxisTickRgb);
        Assert.AreEqual(0, snap.Series[0].TrendlineCount);
        Assert.AreEqual(false, snap.Series[0].HasErrorBars);
    }
}
