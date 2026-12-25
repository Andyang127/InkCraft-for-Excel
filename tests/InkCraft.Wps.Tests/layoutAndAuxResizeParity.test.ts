import { describe, expect, it } from 'vitest';
import { findCanvasSlot, rectsIntersect, type CanvasRect } from '../../src/InkCraft.Wps/src/layout/canvasLayoutEngine';
import { planAuxResize } from '../../src/InkCraft.Wps/src/layout/auxResizePlanner';

describe('CanvasLayoutEngine & AuxResizePlanner parity (TS)', () => {
  it('finds non-overlapping slot and honors layout-presets.json dimensions', () => {
    const occupied: CanvasRect[] = [
      { leftPt: 0, topPt: 0, widthPt: 320, heightPt: 260 },
      { leftPt: 338, topPt: 16, widthPt: 480, heightPt: 300 }
    ];
    const slot = findCanvasSlot({ leftPt: 338, topPt: 16, widthPt: 480, heightPt: 300 }, occupied, 'ppt_widescreen', 18);
    expect(slot.widthPt).toBe(560);
    expect(slot.heightPt).toBe(315);
    for (const occ of occupied) {
      expect(rectsIntersect(slot, occ)).toBe(false);
    }
  });

  it('plans InPlace, GrowInPlace, RelocateSameSheet, MigrateDedicatedSheet and ShrinkAndClearTail identically to C#', () => {
    const current = { startRow: 1, startCol: 5, rows: 6, cols: 3 };

    expect(planAuxResize(current, 6, 3, () => true).action).toBe('InPlace');

    const grow = planAuxResize(current, 10, 3, (r) => r.startRow >= 7);
    expect(grow.action).toBe('GrowInPlace');
    expect(grow.targetRect.rows).toBe(10);

    const relocate = planAuxResize(current, 10, 3, (r) => r.startCol >= 10);
    expect(relocate.action).toBe('RelocateSameSheet');
    expect(relocate.targetRect.startCol).toBeGreaterThanOrEqual(10);
    expect(relocate.oldClearRect?.startCol).toBe(5);

    const migrate = planAuxResize(current, 10, 3, () => false, true);
    expect(migrate.action).toBe('MigrateDedicatedSheet');
    expect(migrate.oldClearRect?.startCol).toBe(5);

    const shrink = planAuxResize(current, 3, 3, () => true);
    expect(shrink.action).toBe('ShrinkAndClearTail');
    expect(shrink.tailClearRect?.startRow).toBe(4);
    expect(shrink.tailClearRect?.rows).toBe(3);
  });
});
