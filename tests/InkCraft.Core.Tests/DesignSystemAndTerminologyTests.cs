using System;
using System.IO;
using System.Linq;
using InkCraft.Core.Config;
using InkCraft.Core.Copy;
using InkCraft.Core.Design;
using InkCraft.Core.Styling;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class DesignSystemAndTerminologyTests
{
    private static readonly string[] ForbiddenCopy = { "俗称", "探活", "测试编辑态", "交付关于", "PoC" };

    [TestMethod]
    public void DesignTokens_LoadsLightFluentDefaultsAndLegacyThemeAliases()
    {
        var tokens = DesignTokens.Current;
        Assert.AreEqual("fluent_modern", tokens.DefaultThemeId);
        Assert.AreEqual("#2B88D8", tokens.ChartPalette.PrimaryHex);
        Assert.AreEqual("#E5874F", tokens.ChartPalette.SecondaryHex);
        Assert.AreEqual("#3AA886", tokens.ChartPalette.TertiaryHex);
        Assert.AreEqual("#F5F7FA", tokens.Ui.CanvasBackgroundHex);

        // Legacy theme IDs map transparently without throwing
        var legacyDefault = ThemeRegistry.GetTheme("ink_blue_orange");
        Assert.AreEqual("fluent_modern", legacyDefault.Id);
        Assert.AreEqual("#2B88D8", legacyDefault.SeriesHex[0]);

        var legacySlate = ThemeRegistry.GetTheme("business_slate");
        Assert.AreEqual("editorial_slate", legacySlate.Id);

        var okabe = ThemeRegistry.GetTheme("academic_okabe");
        Assert.AreEqual("academic_okabe", okabe.Id);
    }

    [TestMethod]
    public void TerminologyRegistry_CoversAll17ChartsAndContainsZeroForbiddenWords()
    {
        var allCharts = TerminologyRegistry.GetAllCharts();
        Assert.IsTrue(allCharts.Count >= 17, $"Expected >= 17 charts, got {allCharts.Count}");

        string[] required17 =
        {
            "pareto", "spc", "histogram", "boxplot",
            "gantt", "dumbbell", "tornado", "quadrant", "lollipop",
            "slope", "step", "bullet", "gauge", "mekko", "waffle", "rose", "panel"
        };

        foreach (var key in required17)
        {
            var term = TerminologyRegistry.GetChartTerm(key);
            Assert.IsNotNull(term, $"Missing terminology entry for {key}");
            Assert.IsFalse(string.IsNullOrWhiteSpace(term!.CanonicalName), key);
            Assert.IsFalse(string.IsNullOrWhiteSpace(term.RequiredColumns), key);
            Assert.IsTrue(term.SampleTable.Count >= 2, $"Missing sample table for {key}");
            var combined = $"{term.CanonicalName} {string.Join(" ", term.Aliases)} {term.Summary} {term.RequiredColumns}";
            foreach (var bad in ForbiddenCopy)
            {
                Assert.IsFalse(combined.Contains(bad), $"Forbidden term '{bad}' found in {key}: {combined}");
            }
        }

        Assert.AreEqual("交付与关于", TerminologyRegistry.GetGroupLabel("ic_grp_delivery"));
        Assert.AreEqual("样式提纯", TerminologyRegistry.GetControlLabel("ic_btn_denoise"));
        Assert.AreEqual("量级缩写", TerminologyRegistry.GetControlLabel("ic_btn_unit_scale"));
        Assert.AreEqual("撤销样式", TerminologyRegistry.GetControlLabel("ic_btn_restore_style"));
        Assert.AreEqual("墨语工作台", TerminologyRegistry.GetControlLabel("ic_btn_poc_pane"));
        Assert.AreEqual("纵轴归零", TerminologyRegistry.GetControlLabel("ic_btn_zero_y"));
    }

    [TestMethod]
    public void DesignTokens_SemanticColorsAndAdaptiveBulletCapWidth_MatchLightFluentStandard()
    {
        var t = DesignTokens.Current;
        Assert.AreEqual(ThemeRegistry.HexToBgr("#2B88D8"), t.Semantic.SlopeUpBgr);
        Assert.AreEqual(ThemeRegistry.HexToBgr("#E5874F"), t.Semantic.SlopeDownBgr);
        Assert.AreEqual(ThemeRegistry.HexToBgr("#A3AEB9"), t.Semantic.SlopeFlatBgr);
        Assert.AreEqual(ThemeRegistry.HexToBgr("#D9535F"), t.Semantic.BulletTargetBgr);
        Assert.AreEqual(ThemeRegistry.HexToBgr("#EBF0F5"), t.ChartChrome.GridlineBgr);
        Assert.AreEqual(0.5f, t.ChartChrome.GridlineWeightPt, 0.001f);

        // Adaptive Bullet target cap width: ratio KPI [0, 0.1] must get 0.00001 (NOT hardcoded 0.01!)
        Assert.AreEqual(0.00001, DesignTokens.ComputeBulletTargetCapWidth(0.1), 1e-9);
        Assert.AreEqual(0.01, DesignTokens.ComputeBulletTargetCapWidth(100.0), 1e-9);
        Assert.AreEqual(1e-6, DesignTokens.ComputeBulletTargetCapWidth(0.001), 1e-12);
    }

    [TestMethod]
    public void SettingsDefaults_UseFluentModernCalibratedThemeId()
    {
        var def = InkCraftSettings.CreateDefault();
        Assert.AreEqual("fluent_modern", def.DefaultThemeId);
    }

    [TestMethod]
    public void Hardening_StyleSnapshotStoreSetCapacityAndWholeColumnSelectionClamp()
    {
        // 1. Dynamic capacity resizing evicts oldest snapshots immediately
        var store = new StyleSnapshotStore(20);
        for (var i = 1; i <= 10; i++)
        {
            store.Put(StyleSnapshotStore.BuildKey("wb", "s1", $"c{i}", "Chart"), new ChartStyleSnapshot());
        }
        Assert.AreEqual(10, store.Count);
        store.SetCapacity(5);
        Assert.AreEqual(5, store.Count);
        Assert.IsFalse(store.TryGet(StyleSnapshotStore.BuildKey("wb", "s1", "c1", "Chart"), out _));
        Assert.IsTrue(store.TryGet(StyleSnapshotStore.BuildKey("wb", "s1", "c10", "Chart"), out _));

        // 2. Whole-column selection A:B (1,048,576 rows) clamps cleanly to UsedRange
        var wholeCols = new InkCraft.Core.Data.GridRect(1, 1, 1048576, 2);
        var used = new InkCraft.Core.Data.GridRect(1, 1, 25, 6);
        var clamped = InkCraft.Core.Data.DynamicRangeExpander.ClampSelectionToUsedRange(wholeCols, used);
        Assert.AreEqual(1, clamped.StartRow);
        Assert.AreEqual(1, clamped.StartCol);
        Assert.AreEqual(25, clamped.Rows);
        Assert.AreEqual(2, clamped.Cols);
    }
}
