using System;
using System.Collections.Generic;
using InkCraft.Core.Data;
using InkCraft.Core.Layout;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class LayoutAndAuxResizeTests
{
    [TestMethod]
    public void CanvasLayoutEngine_FindsNonOverlappingSlotAndHonorsPresets()
    {
        var occupied = new List<CanvasRect>
        {
            new(0, 0, 320, 260),    // UsedRange data block
            new(338, 16, 480, 300)  // Existing chart #1
        };

        var slot = CanvasLayoutEngine.FindSlot(new CanvasRect(338, 16, 480, 300), occupied, "ppt_widescreen", gapPt: 18);
        Assert.AreEqual(560, slot.WidthPt, 1e-6);
        Assert.AreEqual(315, slot.HeightPt, 1e-6);

        foreach (var occ in occupied)
        {
            Assert.IsFalse(slot.Intersects(occ), $"Allocated slot ({slot.LeftPt},{slot.TopPt},{slot.WidthPt},{slot.HeightPt}) overlaps occupied rect");
        }
    }

    [TestMethod]
    public void AuxResizePlanner_HandlesInPlaceGrowShrinkRelocateAndDedicatedFallback()
    {
        var current = new GridRect(startRow: 1, startCol: 5, rows: 6, cols: 3);

        // 1. Same size -> InPlace
        var same = AuxResizePlanner.Plan(current, 6, 3, _ => true);
        Assert.AreEqual(AuxResizeAction.InPlace, same.Action);

        // 2. Grow (+4 rows) with free space below -> GrowInPlace
        var growOk = AuxResizePlanner.Plan(current, 10, 3, rect => rect.StartRow >= 7);
        Assert.AreEqual(AuxResizeAction.GrowInPlace, growOk.Action);
        Assert.AreEqual(10, growOk.TargetRect.Rows);

        // 3. Grow (+4 rows) with collision directly below -> RelocateSameSheet (shifts right)
        var relocate = AuxResizePlanner.Plan(current, 10, 3, rect => rect.StartCol >= 10);
        Assert.AreEqual(AuxResizeAction.RelocateSameSheet, relocate.Action);
        Assert.IsTrue(relocate.TargetRect.StartCol >= 10);
        Assert.IsTrue(relocate.OldClearRect.HasValue);
        Assert.AreEqual(current.StartCol, relocate.OldClearRect!.Value.StartCol);

        // 4. Grow when entire sheet is blocked -> MigrateDedicatedSheet
        var migrate = AuxResizePlanner.Plan(current, 10, 3, _ => false, allowDedicatedSheetFallback: true);
        Assert.AreEqual(AuxResizeAction.MigrateDedicatedSheet, migrate.Action);
        Assert.IsTrue(migrate.OldClearRect.HasValue);

        // 5. Shrink (6 rows -> 3 rows) -> ShrinkAndClearTail with exact tail rect (rows 4..6)
        var shrink = AuxResizePlanner.Plan(current, 3, 3, _ => true);
        Assert.AreEqual(AuxResizeAction.ShrinkAndClearTail, shrink.Action);
        Assert.AreEqual(3, shrink.TargetRect.Rows);
        Assert.IsTrue(shrink.TailClearRect.HasValue);
        Assert.AreEqual(4, shrink.TailClearRect!.Value.StartRow);
        Assert.AreEqual(3, shrink.TailClearRect!.Value.Rows);

        // 6. Column shrinkage (3 cols -> 2 cols) must emit TailColClearRect
        var colShrink = AuxResizePlanner.Plan(current, 6, 2, _ => true);
        Assert.AreEqual(AuxResizeAction.ShrinkAndClearTail, colShrink.Action);
        Assert.IsTrue(colShrink.TailColClearRect.HasValue);
        Assert.AreEqual(7, colShrink.TailColClearRect!.Value.StartCol);
        Assert.AreEqual(1, colShrink.TailColClearRect!.Value.Cols);
    }
}
