import { describe, expect, it } from 'vitest';
import { createWpsChartFromSelection } from '../../src/InkCraft.Wps/src/engine/wpsChartRefreshEngine';
import {
  applyWpsTrendlineOrErrorBar,
  reverseWpsBarCategories,
  syncWpsSecondaryAxisColor,
  zeroWpsYAxis
} from '../../src/InkCraft.Wps/src/native/wpsNativeEnhancementService';
import { evaluateErrorBar, evaluateTrendline, evaluateYAxisZeroing } from '../../src/InkCraft.Wps/src/native/nativeEnhancementRules';
import { extractWpsMetadata } from '../../src/InkCraft.Wps/src/poc2/wpsAuxWriter';
import { captureAndRestoreWpsStyle, globalWpsStyleSnapshotStore } from '../../src/InkCraft.Wps/src/styling/wpsStyleRollbackManager';

function createRichNativeChart(chartType: number, seriesDefs: Array<{
  values: number[];
  xValues?: number[];
  axisGroup?: 1 | 2;
  seriesChartType?: number;
  fillRgb?: number;
  lineRgb?: number;
}>, opts?: { altText?: string }) {
  const axes = new Map<string, any>();
  const ensureAxis = (type: number, group: number) => {
    const k = `${type}:${group}`;
    if (!axes.has(k)) {
      axes.set(k, {
        ScaleType: -4132,
        MinimumScale: 15,
        MinimumScaleIsAuto: true,
        MaximumScale: 100,
        MaximumScaleIsAuto: true,
        ReversePlotOrder: false,
        TickLabelPosition: 0,
        HasTitle: true,
        HasMajorGridlines: true,
        AxisTitle: { Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0x222222 } } } } } } },
        Format: { Line: { Visible: -1, ForeColor: { RGB: 0x333333 }, Weight: 1 } },
        TickLabels: { NumberFormat: '0', Font: { Color: 0x444444 } }
      });
    }
    return axes.get(k);
  };
  ensureAxis(1, 1);
  ensureAxis(2, 1);
  if (seriesDefs.some((s) => s.axisGroup === 2)) ensureAxis(2, 2);

  const series = seriesDefs.map((d) => {
    const trendlines: any[] = [];
    const s: any = {
      AxisGroup: d.axisGroup ?? 1,
      ChartType: d.seriesChartType ?? chartType,
      Values: d.values,
      XValues: d.xValues ?? d.values.map((_, i) => i + 1),
      HasDataLabels: false,
      HasErrorBars: false,
      Format: {
        Fill: { Visible: d.fillRgb !== undefined ? 1 : (d.lineRgb !== undefined ? 0 : 1), ForeColor: { RGB: d.fillRgb ?? 0xb4771f } },
        Line: { Visible: 1, ForeColor: { RGB: d.lineRgb ?? d.fillRgb ?? 0xb4771f } }
      },
      Trendlines: (idx?: number) => {
        if (typeof idx === 'number') return trendlines[idx - 1];
        return {
          get Count() { return trendlines.length; },
          Add: (type: number) => {
            const tl: any = {
              Type: type,
              DisplayEquation: false,
              DisplayRSquared: false,
              Delete: () => {
                const pos = trendlines.indexOf(tl);
                if (pos >= 0) trendlines.splice(pos, 1);
              }
            };
            trendlines.push(tl);
            return tl;
          }
        };
      },
      ErrorBar: () => { s.HasErrorBars = true; },
      ErrorBars: { Delete: () => { s.HasErrorBars = false; } },
      _trendlines: trendlines
    };
    return s;
  });

  const ch: any = {
    ChartType: chartType,
    HasLegend: true,
    ChartArea: { Format: { Line: { Visible: -1 } } },
    HasAxis: (type: number, group = 1) => axes.has(`${type}:${group}`),
    Axes: (type: number, group = 1) => ensureAxis(type, group),
    SeriesCollection: (idx?: number) => (typeof idx === 'number' ? series[idx - 1] : { Count: series.length }),
    _series: series
  };
  const co: any = { Name: 'Chart1', Chart: ch, ShapeRange: { AlternativeText: opts?.altText ?? '' } };
  const sheet: any = { Name: 'S1', CodeName: 'S1', ChartObjects: () => ({ Count: 1 }) };
  const wb: any = { Name: 'B.xlsx', FullName: 'C:\\B.xlsx' };
  return { wb, sheet, co };
}

describe('Phase 2 M2 Whole-Branch Review Regressions (Critical #1 + Important #2-#8)', () => {
  it('Critical #1: Restore reverses ALL 4 native enhancements (ZeroY, BarReverse, Trend/ErrorBar, SecondaryColorSync)', () => {
    globalWpsStyleSnapshotStore.removeByWorkbook('C:\\B.xlsx');

    // 1. ZeroYAxis -> Restore reverts MinimumScale & MinimumScaleIsAuto
    {
      const { wb, sheet, co } = createRichNativeChart(51, [{ values: [20, 60] }]);
      expect(zeroWpsYAxis(wb, sheet, co).success).toBe(true);
      expect(co.Chart.Axes(2, 1).MinimumScale).toBe(0);
      const { key } = captureAndRestoreWpsStyle.buildKey(wb, sheet, co);
      expect(captureAndRestoreWpsStyle.restore(globalWpsStyleSnapshotStore, key, co, sheet).success).toBe(true);
      expect(co.Chart.Axes(2, 1).MinimumScaleIsAuto).toBe(true);
      expect(co.Chart.Axes(2, 1).MinimumScale).toBe(15);
    }

    // 2. BarReverse -> Restore reverts ReversePlotOrder & TickLabelPosition
    {
      const { wb, sheet, co } = createRichNativeChart(57, [{ values: [-10, 40] }]);
      expect(reverseWpsBarCategories(wb, sheet, co).success).toBe(true);
      expect(co.Chart.Axes(1, 1).ReversePlotOrder).toBe(true);
      expect(co.Chart.Axes(1, 1).TickLabelPosition).toBe(-4134);
      const { key } = captureAndRestoreWpsStyle.buildKey(wb, sheet, co);
      expect(captureAndRestoreWpsStyle.restore(globalWpsStyleSnapshotStore, key, co, sheet).success).toBe(true);
      expect(co.Chart.Axes(1, 1).ReversePlotOrder).toBe(false);
      expect(co.Chart.Axes(1, 1).TickLabelPosition).toBe(0);
    }

    // 3. Trendline & ErrorBar -> Restore deletes added trendline / error bars
    {
      const { wb, sheet, co } = createRichNativeChart(51, [{ values: [10, 20, 30] }]);
      expect(applyWpsTrendlineOrErrorBar(wb, sheet, co, { mode: 'trendline', trendlineKind: 'linear' }).success).toBe(true);
      expect(co.Chart._series[0]._trendlines.length).toBe(1);
      const { key } = captureAndRestoreWpsStyle.buildKey(wb, sheet, co);
      expect(captureAndRestoreWpsStyle.restore(globalWpsStyleSnapshotStore, key, co, sheet).success).toBe(true);
      expect(co.Chart._series[0]._trendlines.length).toBe(0);

      expect(applyWpsTrendlineOrErrorBar(wb, sheet, co, { mode: 'errorBar', errorBarKind: 'stdDev' }).success).toBe(true);
      expect(co.Chart._series[0].HasErrorBars).toBe(true);
      expect(captureAndRestoreWpsStyle.restore(globalWpsStyleSnapshotStore, key, co, sheet).success).toBe(true);
      expect(co.Chart._series[0].HasErrorBars).toBe(false);
    }

    // 4. SecondaryAxisColorSync -> Restore reverts primary & secondary axis tick/line/title RGBs
    {
      const { wb, sheet, co } = createRichNativeChart(51, [
        { values: [10, 20], axisGroup: 1, fillRgb: 0xb4771f },
        { values: [0.2, 0.5], axisGroup: 2, seriesChartType: 65, lineRgb: 0x0e7fff }
      ]);
      expect(syncWpsSecondaryAxisColor(wb, sheet, co).success).toBe(true);
      expect(co.Chart.Axes(2, 1).TickLabels.Font.Color).toBe(0xb4771f);
      expect(co.Chart.Axes(2, 2).TickLabels.Font.Color).toBe(0x0e7fff);
      const { key } = captureAndRestoreWpsStyle.buildKey(wb, sheet, co);
      expect(captureAndRestoreWpsStyle.restore(globalWpsStyleSnapshotStore, key, co, sheet).success).toBe(true);
      expect(co.Chart.Axes(2, 1).TickLabels.Font.Color).toBe(0x444444);
      expect(co.Chart.Axes(2, 2).TickLabels.Font.Color).toBe(0x444444);
    }
  });

  it('Important #3, #4, #8: rejects ChartEx/Bubble3D, evaluates ZeroY on primary axis only, and skips aux roles for Trendline', () => {
    // #3: Bubble3D (87) & ChartEx (118, 119, 121, 122)
    expect(evaluateYAxisZeroing(87, false, [1, 2]).errorCode).toBe('IC-E006');
    for (const cx of [87, 118, 119, 121, 122]) {
      expect(evaluateTrendline(cx, 'linear', [1, 2], [1, 2]).errorCode).toBe('IC-E006');
      expect(evaluateErrorBar(cx).errorCode).toBe('IC-E006');
    }

    // #4: Primary all-positive [100, 200] + Secondary mixed-sign [-0.1, 0.2] MUST still zero primary Y axis!
    const dual = createRichNativeChart(51, [
      { values: [100, 200], axisGroup: 1 },
      { values: [-0.1, 0.2], axisGroup: 2, seriesChartType: 65 }
    ]);
    expect(zeroWpsYAxis(dual.wb, dual.sheet, dual.co).success).toBe(true);
    expect(dual.co.Chart.Axes(2, 1).MinimumScale).toBe(0);

    // #8: Trendline skips series 1 transparentSpacer and attaches to series 2 primary!
    const altMeta = '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_B","objectModel":"Chart","chartType":"gantt","sourceSheet":{"name":"S1"},"sourceRange":"A1:C3","auxMode":"dedicatedSheet","auxSheet":{"name":"_InkCraft_Data"},"auxRange":"A1:C3","refreshMode":"staticSnapshot","seriesRoles":[{"index":1,"role":"transparentSpacer"},{"index":2,"role":"primary"}],"degradedFlags":[]}-->';
    const auxChart = createRichNativeChart(
      51,
      [
        { values: [10, 10, 10], axisGroup: 1 },
        { values: [20, 35, 50], axisGroup: 1 }
      ],
      { altText: altMeta }
    );
    expect(applyWpsTrendlineOrErrorBar(auxChart.wb, auxChart.sheet, auxChart.co, { mode: 'trendline', trendlineKind: 'linear' }).success).toBe(true);
    expect(auxChart.co.Chart._series[0]._trendlines.length).toBe(0);
    expect(auxChart.co.Chart._series[1]._trendlines.length).toBe(1);
  });

  it('Important #2, #6, #7: Waffle protects user column widths (never shrinks A..usedCols), Gauge displays real DisplayValue, Bullet degrades to static on skipped blank rows', () => {
    const colWidths = new Map<number, number>();
    const grid = new Map<string, unknown>();
    const names = new Map<string, string>();
    const charts: any[] = [];
    const seed = [
      ['指标', '完成率', '备注'],
      ['Q3', 0.72, '正常']
    ];
    seed.forEach((row, r) => row.forEach((v, c) => grid.set(`${r + 1},${c + 1}`, v)));

    const makeRange = (r1: number, c1: number, r2: number, c2: number) => ({
      Row: r1,
      Column: c1,
      Rows: { Count: r2 - r1 + 1, set RowHeight(_: number) {} },
      Columns: {
        Count: c2 - c1 + 1,
        set ColumnWidth(w: number) {
          for (let c = c1; c <= c2; c++) colWidths.set(c, w);
        }
      },
      Address: `$A$${r1}:$C$${r2}`,
      MergeCells: false,
      NumberFormat: '',
      Interior: { Color: 0 },
      Font: { Bold: false, Size: 9 },
      Borders: { Color: 0, Weight: 2 },
      FormatConditions: { Delete: () => {}, Add: () => ({ Interior: { Color: 0 }, Font: { Color: 0 } }) },
      get Value2() {
        const out: unknown[][] = [];
        for (let r = r1; r <= r2; r++) {
          const line: unknown[] = [];
          for (let c = c1; c <= c2; c++) line.push(grid.get(`${r},${c}`) ?? null);
          out.push(line);
        }
        return out;
      },
      set Value2(v: unknown) {
        if (Array.isArray(v)) v.forEach((row, dr) => Array.isArray(row) && row.forEach((cell, dc) => grid.set(`${r1 + dr},${c1 + dc}`, cell)));
        else grid.set(`${r1},${c1}`, v);
      },
      set Formula(_: unknown) {}
    });

    const ws: any = {
      Name: 'UserSheet',
      get UsedRange() {
        let maxR = 1, maxC = 1;
        for (const k of grid.keys()) {
          const [r, c] = k.split(',').map(Number);
          if (r > maxR) maxR = r;
          if (c > maxC) maxC = c;
        }
        return { Row: 1, Column: 1, Rows: { Count: maxR }, Columns: { Count: maxC }, Left: 0, Top: 0, Width: maxC * 64, Height: maxR * 20 };
      },
      Cells: { Item: (r: number, c: number) => ({ ...makeRange(r, c, r, c), _r: r, _c: c }) },
      Range: (a: any, b?: any) => (typeof a === 'string' ? makeRange(1, 1, 2, 2) : makeRange(a._r, a._c, b._r, b._c)),
      ChartObjects: () => ({
        Count: charts.length,
        Add: () => {
          const sList: any[] = [];
          const co: any = {
            Left: 0, Top: 0, Width: 480, Height: 300,
            ShapeRange: { AlternativeText: '' },
            Chart: {
              ChartType: 0, HasTitle: false, HasLegend: false,
              ChartTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
              ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 0 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
              PlotArea: { Format: { Fill: { Visible: 0 }, Line: { Visible: 0 } } },
              Legend: { Position: -4160, Format: { Line: { Visible: 0 }, Fill: { Visible: 0 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
              Axes: () => ({ HasMajorGridlines: false, HasTitle: false, MinimumScale: 0, MaximumScale: 100, Format: { Line: { Visible: 0, ForeColor: { RGB: 0 }, Weight: 1 } }, MajorGridlines: { Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1, DashStyle: 1 } } }, TickLabels: { NumberFormat: '', Font: { Name: '', Size: 9, Color: 0 } } }),
              ChartGroups: () => ({ FirstSliceAngle: 0, DoughnutHoleSize: 50, GapWidth: 100, Overlap: 0 }),
              SeriesCollection: () => ({
                get Count() { return sList.length; },
                NewSeries: () => {
                  const s: any = {
                    Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } },
                    Points: () => ({ Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 } } } }),
                    ErrorBar: () => {},
                    ErrorBars: { EndStyle: 1, Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1 } } },
                    DataLabels: () => ({ ShowValue: false, Position: 0, Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } })
                  };
                  sList.push(s);
                  return s;
                }
              })
            }
          };
          charts.push(co);
          return co;
        }
      })
    };
    const wb: any = {
      Names: { Add: (n: string, ref: string) => names.set(n, ref) },
      Worksheets: { Count: 1, Item: () => ws, Add: () => ws }
    };

    // #2: Waffle same-sheet MUST NOT narrow user columns 1..3!
    const wRes = createWpsChartFromSelection(wb, ws, makeRange(1, 1, 2, 2), { chartType: 'waffle', auxMode: 'sameSheetRight' });
    expect(wRes.success).toBe(true);
    expect(colWidths.has(1)).toBe(false);
    expect(colWidths.has(2)).toBe(false);
    expect(colWidths.has(3)).toBe(false);

    // #6: Gauge clamped value 125 on [0, 100] MUST show real DisplayValue 125 in chart title!
    grid.clear();
    const gSeed = [
      ['指标', '当前值', '最小值', '最大值', '低阈', '高阈'],
      ['达成率', 125, 0, 100, 60, 85]
    ];
    gSeed.forEach((row, r) => row.forEach((v, c) => grid.set(`${r + 1},${c + 1}`, v)));
    const gRes = createWpsChartFromSelection(wb, ws, makeRange(1, 1, 2, 6), { chartType: 'gauge', auxMode: 'sameSheetRight' });
    expect(gRes.success).toBe(true);
    expect(charts[charts.length - 1].Chart.ChartTitle.Text).toContain('125');

    // #7: Bullet with a skipped blank row in selection degrades safely to staticSnapshot (no misaligned formulas!)
    grid.clear();
    const bSeed = [
      ['指标', '实际值', '目标值', '差', '中', '优'],
      ['营收', 80, 90, 60, 85, 100],
      ['', '', '', '', '', ''], // blank separator row skipped by DataSanitizer!
      ['毛利', 48, 55, 35, 50, 70]
    ];
    bSeed.forEach((row, r) => row.forEach((v, c) => grid.set(`${r + 1},${c + 1}`, v)));
    const bRes = createWpsChartFromSelection(wb, ws, makeRange(1, 1, 4, 6), { chartType: 'bullet', auxMode: 'sameSheetRight' });
    expect(bRes.success).toBe(true);
    const bMeta = extractWpsMetadata(charts[charts.length - 1].ShapeRange.AlternativeText)!;
    expect(bMeta.refreshMode).toBe('staticSnapshot');
    expect(bRes.warnings?.some((w) => w.includes('空行') || w.includes('静态快照'))).toBe(true);
  });
});
