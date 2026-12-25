import { describe, expect, it } from 'vitest';
import {
  applyWpsTrendlineOrErrorBar,
  reverseWpsBarCategories,
  syncWpsSecondaryAxisColor,
  zeroWpsYAxis
} from '../../src/InkCraft.Wps/src/native/wpsNativeEnhancementService';
import { globalWpsStyleSnapshotStore } from '../../src/InkCraft.Wps/src/styling/wpsStyleRollbackManager';

function createMockNativeChart(chartType: number, seriesDefs: Array<{
  values: number[];
  xValues?: number[];
  axisGroup?: 1 | 2;
  seriesChartType?: number;
  fillRgb?: number;
  lineRgb?: number;
}>, opts?: { logScale?: boolean; altText?: string }) {
  const axes = new Map<string, any>();
  const hasSecondary = seriesDefs.some((s) => s.axisGroup === 2);

  const ensureAxis = (type: number, group: number) => {
    const k = `${type}:${group}`;
    if (!axes.has(k)) {
      axes.set(k, {
        ScaleType: opts?.logScale && type === 2 && group === 1 ? -4133 : -4132,
        MinimumScale: 10,
        MaximumScale: 100,
        ReversePlotOrder: false,
        TickLabelPosition: 0,
        HasTitle: true,
        HasMajorGridlines: true,
        AxisTitle: { Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
        Format: { Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } },
        TickLabels: { NumberFormat: '0', Font: { Color: 0 } }
      });
    }
    return axes.get(k);
  };
  ensureAxis(1, 1);
  ensureAxis(2, 1);
  if (hasSecondary) ensureAxis(2, 2);

  const series = seriesDefs.map((d) => {
    const trendlines: any[] = [];
    const errorBarCalls: any[] = [];
    return {
      AxisGroup: d.axisGroup ?? 1,
      ChartType: d.seriesChartType ?? chartType,
      Values: d.values,
      XValues: d.xValues ?? d.values.map((_, i) => i + 1),
      HasDataLabels: false,
      Format: {
        Fill: { Visible: d.fillRgb !== undefined ? 1 : (d.lineRgb !== undefined ? 0 : 1), ForeColor: { RGB: d.fillRgb ?? 0xb4771f } },
        Line: { Visible: 1, ForeColor: { RGB: d.lineRgb ?? d.fillRgb ?? 0xb4771f } }
      },
      Trendlines: () => ({
        Count: trendlines.length,
        Add: (type: number) => {
          const tl = { Type: type, DisplayEquation: false, DisplayRSquared: false };
          trendlines.push(tl);
          return tl;
        }
      }),
      ErrorBar: (...args: any[]) => { errorBarCalls.push(args); },
      _trendlines: trendlines,
      _errorBarCalls: errorBarCalls
    };
  });

  const ch: any = {
    ChartType: chartType,
    HasLegend: true,
    ChartArea: { Format: { Line: { Visible: 1 } } },
    HasAxis: (type: number, group = 1) => axes.has(`${type}:${group}`),
    Axes: (type: number, group = 1) => ensureAxis(type, group),
    SeriesCollection: (idx?: number) => {
      if (typeof idx === 'number') return series[idx - 1];
      return { Count: series.length };
    },
    _axes: axes,
    _series: series
  };
  const co: any = { Name: 'Chart 1', Chart: ch, ShapeRange: { AlternativeText: opts?.altText ?? '' } };
  const sheet: any = { Name: 'Sheet1', CodeName: 'Sheet1', ChartObjects: () => ({ Count: 1 }) };
  const wb: any = { Name: 'Book1.xlsx', FullName: 'C:\\Book1.xlsx' };
  return { wb, sheet, co };
}

describe('M2 Native Enhancement Service (Review Focus #1-#3 + Rollback)', () => {
  it('enforces Y-axis zeroing 4-branch sign handling, guards (3D/100%/log), and captures rollback snapshot', () => {
    globalWpsStyleSnapshotStore.removeByWorkbook('C:\\Book1.xlsx');
    // 3D rejected
    const c3d = createMockNativeChart(54, [{ values: [10, 20] }]);
    expect(zeroWpsYAxis(c3d.wb, c3d.sheet, c3d.co).errorCode).toBe('IC-E006');

    // 100% stacked rejected
    const c100 = createMockNativeChart(53, [{ values: [10, 20] }]);
    expect(zeroWpsYAxis(c100.wb, c100.sheet, c100.co).errorCode).toBe('IC-E006');

    // Log scale rejected
    const cLog = createMockNativeChart(51, [{ values: [10, 20] }], { logScale: true });
    expect(zeroWpsYAxis(cLog.wb, cLog.sheet, cLog.co).errorCode).toBe('IC-E006');

    // All positive sets MinimumScale = 0 and captures rollback snapshot
    const cPos = createMockNativeChart(51, [{ values: [20, 50] }]);
    const rPos = zeroWpsYAxis(cPos.wb, cPos.sheet, cPos.co);
    expect(rPos.success).toBe(true);
    expect(cPos.co.Chart.Axes(2, 1).MinimumScale).toBe(0);
    expect(globalWpsStyleSnapshotStore.size).toBeGreaterThanOrEqual(1);

    // All negative sets MaximumScale = 0 when confirmed
    const cNeg = createMockNativeChart(51, [{ values: [-50, -10] }]);
    const rNeg = zeroWpsYAxis(cNeg.wb, cNeg.sheet, cNeg.co, () => true);
    expect(rNeg.success).toBe(true);
    expect(cNeg.co.Chart.Axes(2, 1).MaximumScale).toBe(0);

    // Mixed sign skips cleanly without mutating MinimumScale
    const cMix = createMockNativeChart(51, [{ values: [-10, 20] }]);
    const rMix = zeroWpsYAxis(cMix.wb, cMix.sheet, cMix.co);
    expect(rMix.success).toBe(true);
    expect(cMix.co.Chart.Axes(2, 1).MinimumScale).toBe(10);
  });

  it('reverses 2D bar categories WITHOUT touching xlValue.TickLabelPosition and sets Low (-4134) on negatives', () => {
    const cPos = createMockNativeChart(57, [{ values: [10, 30] }]);
    const rPos = reverseWpsBarCategories(cPos.wb, cPos.sheet, cPos.co);
    expect(rPos.success).toBe(true);
    expect(cPos.co.Chart.Axes(1, 1).ReversePlotOrder).toBe(true);
    expect(cPos.co.Chart.Axes(2, 1).TickLabelPosition).toBe(0); // NEVER High (-4127 or 4)!

    const cNeg = createMockNativeChart(57, [{ values: [-15, 30] }]);
    const rNeg = reverseWpsBarCategories(cNeg.wb, cNeg.sheet, cNeg.co);
    expect(rNeg.success).toBe(true);
    expect(cNeg.co.Chart.Axes(1, 1).ReversePlotOrder).toBe(true);
    expect(cNeg.co.Chart.Axes(1, 1).TickLabelPosition).toBe(-4134); // xlTickLabelPositionLow
    expect(cNeg.co.Chart.Axes(2, 1).TickLabelPosition).toBe(0);
  });

  it('enforces Trendline domain checks (IC-E011), blocks stacked trendlines (IC-E006), allows stacked error bars, and syncs secondary axis color', () => {
    // Stacked column rejects trendline (IC-E006) but allows error bar
    const cStack = createMockNativeChart(52, [{ values: [10, 20, 30] }]);
    const rTr = applyWpsTrendlineOrErrorBar(cStack.wb, cStack.sheet, cStack.co, { mode: 'trendline', trendlineKind: 'linear' });
    expect(rTr.success).toBe(false);
    expect(rTr.errorCode).toBe('IC-E006');

    const rEb = applyWpsTrendlineOrErrorBar(cStack.wb, cStack.sheet, cStack.co, { mode: 'errorBar', errorBarKind: 'stdDev' });
    expect(rEb.success).toBe(true);
    expect(cStack.co.Chart._series[0]._errorBarCalls.length).toBe(1);

    // Exponential with Y <= 0 fails with IC-E011 before adding any trendline
    const cExpBad = createMockNativeChart(4, [{ values: [10, 0, 20], xValues: [1, 2, 3] }]);
    const rExp = applyWpsTrendlineOrErrorBar(cExpBad.wb, cExpBad.sheet, cExpBad.co, { mode: 'trendline', trendlineKind: 'exponential' });
    expect(rExp.success).toBe(false);
    expect(rExp.errorCode).toBe('IC-E011');
    expect(cExpBad.co.Chart._series[0]._trendlines.length).toBe(0);

    // Secondary axis color sync: fails IC-E006 when no secondary axis
    const cNoSec = createMockNativeChart(51, [{ values: [10, 20], axisGroup: 1 }]);
    expect(syncWpsSecondaryAxisColor(cNoSec.wb, cNoSec.sheet, cNoSec.co).errorCode).toBe('IC-E006');

    // Syncs primary & secondary colors ignoring auxiliary series roles
    const altMeta = '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_1","objectModel":"Chart","chartType":"pareto","sourceSheet":{"name":"Sheet1"},"sourceRange":"A1:B4","auxMode":"dedicatedSheet","auxSheet":{"name":"_InkCraft_Data"},"auxRange":"A1:D4","refreshMode":"staticSnapshot","seriesRoles":[{"index":1,"role":"transparentSpacer"},{"index":2,"role":"primary"},{"index":3,"role":"accent"}],"degradedFlags":[]}-->';
    const cDual = createMockNativeChart(
      51,
      [
        { values: [5, 5], axisGroup: 1, fillRgb: 0x000000 },   // auxiliary spacer -> ignored!
        { values: [10, 20], axisGroup: 1, fillRgb: 0xb4771f }, // primary blue
        { values: [0.5, 1.0], axisGroup: 2, seriesChartType: 65, lineRgb: 0x0e7fff } // secondary orange line
      ],
      { altText: altMeta }
    );
    const rSync = syncWpsSecondaryAxisColor(cDual.wb, cDual.sheet, cDual.co);
    expect(rSync.success).toBe(true);
    expect(cDual.co.Chart.Axes(2, 1).TickLabels.Font.Color).toBe(0xb4771f);
    expect(cDual.co.Chart.Axes(2, 2).TickLabels.Font.Color).toBe(0x0e7fff);
  });
});
