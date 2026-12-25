import { describe, expect, it } from 'vitest';
import { calculateQuadrant } from '../../src/InkCraft.Wps/src/charts/quadrant';
import { ErrorCodes } from '../../src/InkCraft.Wps/src/charts/types';
import { captureAndRestoreWpsStyle } from '../../src/InkCraft.Wps/src/styling/wpsStyleRollbackManager';
import { StyleSnapshotStore } from '../../src/InkCraft.Wps/src/styling/styleSnapshotStore';

describe('Task 4 Deferred Minors (Quadrant NaN Crosshair & Outlier Protected Role)', () => {
  it('rejects NaN and Infinity custom crosshairs in QuadrantCalculator with IC-E002', () => {
    const pts = [
      { label: 'A', x: 1, y: 2 },
      { label: 'B', x: 3, y: 4 }
    ];
    const r1 = calculateQuadrant(pts, { crosshairMode: 'custom', customXCross: Number.NaN, customYCross: 2 });
    expect(r1.success).toBe(false);
    expect(r1.errorCode).toBe(ErrorCodes.InvalidNumericOrDomainValue);

    const r2 = calculateQuadrant(pts, { crosshairMode: 'custom', customXCross: 2, customYCross: Number.POSITIVE_INFINITY });
    expect(r2.success).toBe(false);
    expect(r2.errorCode).toBe(ErrorCodes.InvalidNumericOrDomainValue);
  });

  it('protects outlier series role during style snapshot capture and uses canonical -1 for MsoTrue border restore', () => {
    const store = new StyleSnapshotStore(10);
    const s1 = { Format: { Fill: { ForeColor: { RGB: 0x111111 } }, Line: { ForeColor: { RGB: 0x111111 } } }, HasDataLabels: false };
    const sOutlier = { Format: { Fill: { ForeColor: { RGB: 0x2827d6 } }, Line: { ForeColor: { RGB: 0x2827d6 } } }, HasDataLabels: false };
    const ch: any = {
      HasLegend: true,
      ChartArea: { Format: { Line: { Visible: -1 } } },
      Axes: () => ({ TickLabels: { NumberFormat: '0' } }),
      SeriesCollection: (i?: number) => (typeof i === 'number' ? [s1, sOutlier][i - 1] : { Count: 2 })
    };
    const co: any = {
      Name: 'SPC1',
      Chart: ch,
      ShapeRange: {
        AlternativeText:
          '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_SPC","objectModel":"Chart","chartType":"spc","sourceSheet":{"name":"S1"},"sourceRange":"A1:B6","auxMode":"dedicatedSheet","auxSheet":{"name":"_InkCraft_Data"},"auxRange":"A1:J6","refreshMode":"staticSnapshot","seriesRoles":[{"index":1,"role":"primary"},{"index":2,"role":"outlier"}],"degradedFlags":[]}-->'
      }
    };
    captureAndRestoreWpsStyle.capture(store, 'wb|S1|IC_SPC|Chart', co);
    ch.ChartArea.Format.Line.Visible = 0;
    sOutlier.Format.Fill.ForeColor.RGB = 0x00ff00;
    captureAndRestoreWpsStyle.restore(store, 'wb|S1|IC_SPC|Chart', co);
    // Border restored with canonical MsoTrue (-1)
    expect(ch.ChartArea.Format.Line.Visible).toBe(-1);
    // Outlier series skipped (protected role, never overwritten by snapshot restore)
    expect(sOutlier.Format.Fill.ForeColor.RGB).toBe(0x00ff00);
  });
});
