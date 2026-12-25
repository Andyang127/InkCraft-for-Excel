using InkCraft.Core.Styling;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class M1StyleAndRollbackTests
{
    [TestMethod]
    public void NumberFormatCatalog_LoadsEmbeddedSharedRulesForKAndM()
    {
        var k = NumberFormatCatalog.GetFormat("K");
        var m = NumberFormatCatalog.GetFormat("M");
        var wan = NumberFormatCatalog.GetFormat("wan");

        Assert.IsNotNull(k);
        Assert.AreEqual("customNumberFormat", k!.Mode);
        Assert.AreEqual("0.0,\"K\"", k.FormatCode);

        Assert.IsNotNull(m);
        Assert.AreEqual("customNumberFormat", m!.Mode);
        Assert.AreEqual("0.0,,\"M\"", m.FormatCode);

        Assert.IsNotNull(wan);
        Assert.AreEqual("scaledHelperColumn", wan!.Mode);
        Assert.IsNull(wan.FormatCode);
        Assert.AreEqual(10000, NumberFormatCatalog.AuditThresholdMinAbsMax);
    }

    [TestMethod]
    public void StyleSnapshotStore_EnforcesLru20CrossSheetIsolationAndWorkbookEviction()
    {
        var store = new StyleSnapshotStore(capacity: 20);

        var keyS1 = StyleSnapshotStore.BuildKey("wb1", "Sheet1", "Chart 1", "Chart");
        var keyS2 = StyleSnapshotStore.BuildKey("wb1", "Sheet2", "Chart 1", "Chart");
        store.Put(keyS1, new ChartStyleSnapshot { ChartAreaBorderVisible = false, LegendPosition = -4160 });
        store.Put(keyS2, new ChartStyleSnapshot { ChartAreaBorderVisible = true, LegendPosition = -4152 });

        // Cross-sheet same-name chart isolation
        Assert.IsTrue(store.TryGet(keyS1, out var s1));
        Assert.IsTrue(store.TryGet(keyS2, out var s2));
        Assert.IsFalse(s1!.ChartAreaBorderVisible);
        Assert.IsTrue(s2!.ChartAreaBorderVisible);

        // LRU capacity 20: add 19 more entries -> oldest (keyS1) gets evicted on 21st!
        // Access keyS2 first so keyS1 is LRU
        _ = store.TryGet(keyS2, out _);
        for (var i = 0; i < 19; i++)
        {
            var k = StyleSnapshotStore.BuildKey("wb2", "S", $"C{i}", "Chart");
            store.Put(k, new ChartStyleSnapshot { LegendPosition = i });
        }
        Assert.AreEqual(20, store.Count);
        Assert.IsFalse(store.TryGet(keyS1, out _), "Oldest entry must be evicted at capacity 20");
        Assert.IsTrue(store.TryGet(keyS2, out _), "Recently accessed entry must remain");

        // Workbook close removes only that workbook's entries
        store.RemoveByWorkbook("wb2");
        Assert.AreEqual(1, store.Count);
        Assert.IsTrue(store.TryGet(keyS2, out _));
    }
}
