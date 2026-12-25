using System;
using System.Linq;
using InkCraft.Core.Charts;
using InkCraft.Core.Styling;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class ThemeAndRestyleTests
{
    [TestMethod]
    public void ThemeRegistry_LoadsAllThreeThemesFromSharedJsonWithExactBgrConversion()
    {
        var all = ThemeRegistry.GetThemes();
        Assert.AreEqual(3, all.Count);
        CollectionAssert.Contains(all.Select(t => t.Id).ToList(), "ink_blue_orange");
        CollectionAssert.Contains(all.Select(t => t.Id).ToList(), "academic_okabe");
        CollectionAssert.Contains(all.Select(t => t.Id).ToList(), "business_slate");

        var okabe = ThemeRegistry.GetTheme("academic_okabe");
        Assert.AreEqual("#0072B2", okabe.SeriesHex[0]);
        // #0072B2 -> R=0x00, G=0x72, B=0xB2 -> BGR = 0x00B27200
        Assert.AreEqual(0x00B27200, ThemeRegistry.HexToBgr("#0072B2"));
        Assert.AreEqual(0x00B27200, okabe.SeriesRgb[0]);
    }

    [TestMethod]
    public void Boxplot_NegativeQ1_ComputesShiftedBaselineSoBaseSpacerIsNonNegative()
    {
        var res = BoxplotCalculator.Calculate(
            new[] { new BoxplotGroupInput { Name = "NegGroup", Values = new double[] { -20, -10, -5, 0, 5 } } });

        Assert.IsTrue(res.Success);
        var plan = res.Value!;
        var g = plan.Groups[0];

        Assert.IsTrue(plan.BaselineOffset < 0, "Negative Q1 boxplot must compute negative BaselineOffset");
        Assert.IsTrue(g.BaseSpacer >= 0, "Shifted BaseSpacer must be >= 0 so stacked columns never detach across 0");
        Assert.AreEqual(g.Q1, plan.BaselineOffset + g.BaseSpacer, 1e-9);
        Assert.AreEqual(g.Median, plan.BaselineOffset + g.BaseSpacer + g.LowerBoxHeight, 1e-9);
        Assert.AreEqual(g.Q3, plan.BaselineOffset + g.BaseSpacer + g.LowerBoxHeight + g.UpperBoxHeight, 1e-9);
    }

    [TestMethod]
    public void Boxplot_PositiveData_KeepsBaselineOffsetZero()
    {
        var res = BoxplotCalculator.Calculate(
            new[] { new BoxplotGroupInput { Name = "PosGroup", Values = new double[] { 10, 12, 14, 16, 18 } } });

        Assert.IsTrue(res.Success);
        Assert.AreEqual(0.0, res.Value!.BaselineOffset, 1e-9);
        Assert.AreEqual(res.Value.Groups[0].Q1, res.Value.Groups[0].BaseSpacer, 1e-9);
    }
}
