import { describe, expect, it } from 'vitest';
import { StyleSnapshotStore, buildSnapshotKey } from '../../src/InkCraft.Wps/src/styling/styleSnapshotStore';
import { captureAndRestoreWpsStyle } from '../../src/InkCraft.Wps/src/styling/wpsStyleRollbackManager';
import { applyWpsUnitScale } from '../../src/InkCraft.Wps/src/styling/wpsUnitScaleService';

describe('M1 Unit Scale & Group-Aware LRU Style Rollback (TS)', () => {
  it('enforces LRU capacity 20, cross-sheet isolation, and workbook eviction', () => {
    const store = new StyleSnapshotStore(20);
    const k1 = buildSnapshotKey('wb1', 'Sheet1', 'Chart 1', 'Chart');
    const k2 = buildSnapshotKey('wb1', 'Sheet2', 'Chart 1', 'Chart');
    store.put(k1, { hasLegend: false, valueAxisNumberFormat: 'General', seriesColors: [] });
    store.put(k2, { hasLegend: true, valueAxisNumberFormat: '0.0,"K"', seriesColors: [] });

    expect(store.get(k1)?.hasLegend).toBe(false);
    expect(store.get(k2)?.hasLegend).toBe(true); // k2 is now MRU

    for (let i = 0; i < 19; i++) {
      store.put(buildSnapshotKey('wb2', 'S', `C${i}`, 'Chart'), {
        hasLegend: true,
        valueAxisNumberFormat: 'General',
        seriesColors: []
      });
    }
    expect(store.size).toBe(20);
    expect(store.get(k1)).toBeUndefined();
    expect(store.get(k2)).toBeDefined();

    store.removeByWorkbook('wb2');
    expect(store.size).toBe(1);
    expect(store.get(k2)).toBeDefined();
  });

  it('applies K/M custom number formats protecting transparentSpacer, rejects RangeVisual with IC-E006, and rolls back style', () => {
    const spacer = {
      HasDataLabels: false,
      DataLabels: () => ({ NumberFormat: 'General' }),
      Format: { Fill: { Visible: 0, ForeColor: { RGB: 0 } }, Line: { Visible: 0, ForeColor: { RGB: 0 } } }
    };
    const primary = {
      HasDataLabels: true,
      _dl: { NumberFormat: 'General' },
      DataLabels() { return this._dl; },
      Format: { Fill: { Visible: 1, ForeColor: { RGB: 0x112233 } }, Line: { Visible: 1, ForeColor: { RGB: 0x112233 } } }
    };
    const valAxis = { TickLabels: { NumberFormat: 'General' } };
    const co: any = {
      Name: 'Chart 1',
      ShapeRange: {
        AlternativeText:
          '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_1","objectModel":"Chart","chartType":"gantt","sourceSheet":{"name":"S1"},"sourceRange":"A1:C3","auxMode":"sameSheetRight","auxSheet":{"name":"S1"},"auxRange":"E1:G3","refreshMode":"liveFormula","seriesRoles":[{"index":1,"role":"transparentSpacer"},{"index":2,"role":"primary"}],"degradedFlags":[]}-->'
      },
      Chart: {
        HasLegend: true,
        ChartArea: { Format: { Line: { Visible: 1 } } },
        Axes: () => valAxis,
        SeriesCollection: (i?: number) => (typeof i === 'number' ? [spacer, primary][i - 1] : { Count: 2 })
      }
    };

    const store = new StyleSnapshotStore(20);
    const snapKey = buildSnapshotKey('wb1', 'S1', 'IC_1', 'Chart');
    captureAndRestoreWpsStyle.capture(store, snapKey, co);

    const res = applyWpsUnitScale(co, 'K');
    expect(res.success).toBe(true);
    expect(valAxis.TickLabels.NumberFormat).toBe('0.0,"K"');
    expect(primary._dl.NumberFormat).toBe('0.0,"K"');
    expect(spacer.Format.Fill.Visible).toBe(0);

    // Rollback restores original format
    const restored = captureAndRestoreWpsStyle.restore(store, snapKey, co);
    expect(restored.success).toBe(true);
    expect(valAxis.TickLabels.NumberFormat).toBe('General');
    expect(primary._dl.NumberFormat).toBe('General');

    // RangeVisual (Waffle) rejected with IC-E006
    const waffle: any = {
      ShapeRange: {
        AlternativeText:
          '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_W","objectModel":"RangeVisual","chartType":"waffle","sourceSheet":{"name":"S1"},"sourceRange":"A1","auxMode":"dedicatedSheet","auxSheet":{"name":"_InkCraft_Data"},"auxRange":"A1:J10","refreshMode":"staticSnapshot","seriesRoles":[],"degradedFlags":[]}-->'
      }
    };
    const waffleRes = applyWpsUnitScale(waffle, 'K');
    expect(waffleRes.success).toBe(false);
    expect(waffleRes.errorCode).toBe('IC-E006');
  });
});
