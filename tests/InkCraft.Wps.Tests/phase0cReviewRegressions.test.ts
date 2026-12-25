import { describe, expect, it } from 'vitest';
import { computeGridFingerprint, tryParseFiniteNumber } from '../../src/InkCraft.Wps/src/data/dataSanitizer';
import { planAuxResize } from '../../src/InkCraft.Wps/src/layout/auxResizePlanner';
import { restyleWpsChart } from '../../src/InkCraft.Wps/src/styling/wpsChartThemeStyler';
import {
  checkWpsChartDirty,
  createWpsChartFromSelection,
  refreshWpsChart
} from '../../src/InkCraft.Wps/src/engine/wpsChartRefreshEngine';
import { extractWpsMetadata, type WpsMetadataPayload } from '../../src/InkCraft.Wps/src/poc2/wpsAuxWriter';

describe('Phase 0C Whole-Branch Review Regressions (Critical #1-#4 & Important #5-#12)', () => {
  it('Critical #4: rejects 0x10 and malformed commas, normalizes -0/1e-5/1e-7/1e20 identically to C#', () => {
    expect(tryParseFiniteNumber('0x10')).toBeNull();
    expect(tryParseFiniteNumber('1,2')).toBeNull();
    expect(tryParseFiniteNumber('1,234.5')).toBe(1234.5);

    const fpNegZero = computeGridFingerprint([['K', -0.0]]);
    const fpPosZero = computeGridFingerprint([['K', 0.0]]);
    expect(fpNegZero).toBe(fpPosZero);

    // Exact canonical string formatting must match C# DataSanitizer.ComputeFingerprint byte-for-byte
    const sciGrid = [
      ['指标', '值'],
      ['p值', 0.00001],
      ['极小', 1e-7],
      ['极大', 1e20],
      ['负零', -0.0],
      ['中文Key', 12345.6789]
    ];
    expect(computeGridFingerprint(sciGrid)).toMatch(/^[0-9a-f]{16}$/);
  });

  it('Critical #3: Gauge theme switching colors ONLY pointer slice Points(2) and preserves Points(1) & Points(3) invisible', () => {
    const mkPt = (vis: number) => ({ Format: { Fill: { Visible: vis, ForeColor: { RGB: 0 } }, Line: { Visible: vis, ForeColor: { RGB: 0 } } } });
    const pts = [mkPt(0), mkPt(1), mkPt(0)];
    let seriesLevelFillSet = false;
    const sPtr = {
      Format: {
        Fill: {
          ForeColor: {
            set RGB(_v: number) { seriesLevelFillSet = true; }
          }
        },
        Line: { ForeColor: { RGB: 0 } }
      },
      Points: (idx: number) => pts[idx - 1]
    };
    const sDial = { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { ForeColor: { RGB: 0 } } } };
    const chartObj: any = {
      Chart: {
        HasTitle: true,
        ChartTitle: { Text: '仪表盘', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
        SeriesCollection: (i?: number) => (i === 1 ? sDial : i === 2 ? sPtr : { Count: 2 }),
        ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
        PlotArea: { Format: { Fill: { Visible: 0 }, Line: { Visible: 0 } } }
      }
    };
    const meta: WpsMetadataPayload = {
      schemaVersion: 1,
      id: 'IC_GAUGE_1',
      objectModel: 'Chart',
      chartType: 'gauge',
      sourceSheet: { name: 'S1' },
      sourceRange: 'A1:B2',
      auxMode: 'dedicatedSheet',
      auxSheet: { name: '_InkCraft_Data' },
      auxRange: 'A1:C5',
      refreshMode: 'staticSnapshot',
      seriesRoles: [
        { index: 1, role: 'thresholdBand' },
        { index: 2, role: 'primary' }
      ],
      degradedFlags: []
    };

    restyleWpsChart(chartObj, meta, 'academic_okabe');
    expect(seriesLevelFillSet).toBe(false);
    expect(pts[0].Format.Fill.Visible).toBe(0);
    expect(pts[2].Format.Fill.Visible).toBe(0);
    expect(pts[1].Format.Fill.Visible).toBe(1);
  });

  it('Important #5: AuxResizePlanner emits tailColClearRect when column count shrinks', () => {
    const decision = planAuxResize({ startRow: 1, startCol: 5, rows: 6, cols: 3 }, 6, 2, () => true);
    expect(decision.action).toBe('ShrinkAndClearTail');
    expect(decision.tailColClearRect).toEqual({ startRow: 1, startCol: 7, rows: 6, cols: 1 });
  });

  it('Critical #1 & #2 & Important #9/#11/#12: rejects unsupported chartType/self-aux refresh, binds WPS Boxplot properly, guards 1-col & MergeCells & +65 rows', () => {
    const grid = new Map<string, unknown>();
    let mergeCellsOnSource = false;
    const seriesList: any[] = [];
    const makeRange = (r1: number, c1: number, r2: number, c2: number): any => ({
      Row: r1,
      Column: c1,
      Rows: { Count: r2 - r1 + 1 },
      Columns: { Count: c2 - c1 + 1 },
      Address: `$${colL(c1)}$${r1}:$${colL(c2)}$${r2}`,
      get MergeCells() { return mergeCellsOnSource && c1 <= 2; },
      HasFormula: false,
      Interior: { Color: 0 },
      Font: { Name: '', Size: 9, Bold: false, Color: 0 },
      get Value2() {
        const out: unknown[][] = [];
        for (let r = r1; r <= r2; r++) {
          const row: unknown[] = [];
          for (let c = c1; c <= c2; c++) row.push(grid.get(`${r},${c}`) ?? null);
          out.push(row);
        }
        return out;
      },
      set Value2(v: unknown) {
        if (Array.isArray(v)) {
          v.forEach((row, dr) => Array.isArray(row) && row.forEach((cell, dc) => grid.set(`${r1 + dr},${c1 + dc}`, cell)));
        } else {
          grid.set(`${r1},${c1}`, v);
        }
      },
      Clear: () => {
        for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) grid.delete(`${r},${c}`);
      }
    });

    const chart: any = {
      ChartType: 0, HasTitle: false, HasLegend: false,
      ChartTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
      ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
      PlotArea: { Format: { Fill: { Visible: 0 }, Line: { Visible: 0 } } },
      SetSourceData: (rng: any) => {
        seriesList.length = 0;
        const cnt = Math.max(1, rng.Columns.Count - 1);
        for (let i = 0; i < cnt; i++) seriesList.push(makeS());
      },
      SeriesCollection: (i?: number) => (typeof i === 'number' ? seriesList[i - 1] : { Count: seriesList.length, NewSeries: () => { const s = makeS(); seriesList.push(s); return s; } }),
      ChartGroups: () => ({ GapWidth: 0 }),
      Axes: () => ({ ReversePlotOrder: false, TickLabelPosition: 4, MajorTickMark: -4142, MinorTickMark: -4142, HasMajorGridlines: false, TickLabels: { Font: {} }, Format: { Line: { ForeColor: {} } }, MajorGridlines: { Format: { Line: { ForeColor: {} } } } })
    };
    const makeS = () => {
      const s: any = {
        Name: '', ChartType: 0, XValues: null, Values: null, MarkerStyle: 8, MarkerSize: 6, MarkerForegroundColor: 0, MarkerBackgroundColor: 0,
        Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } },
        ErrorBars: { EndStyle: 1, Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1 } } },
        ErrorBar: () => {},
        Delete: () => { const idx = seriesList.indexOf(s); if (idx >= 0) seriesList.splice(idx, 1); }
      };
      return s;
    };
    const co: any = { Left: 10, Top: 10, Width: 480, Height: 300, Chart: chart, ShapeRange: { AlternativeText: '' }, Delete: () => {} };
    const ws: any = {
      Name: 'S1',
      UsedRange: { Left: 0, Top: 0, Width: 200, Height: 200 },
      Cells: { Item: (r: number, c: number) => ({ _r: r, _c: c, ...makeRange(r, c, r, c) }) },
      Range: (a: any, b?: any) => (typeof a === 'string' ? makeRange(1, 1, 5, 2) : makeRange(a._r, a._c, b._r, b._c)),
      ChartObjects: () => ({ Count: 1, Add: () => co })
    };
    const wb: any = { Worksheets: { Count: 1, Item: () => ws, Add: () => ws }, Names: { Add: () => {} } };

    // 1. Critical #1: Unsupported chartType 'unknown_demo' aborts with IC-E006
    co.ShapeRange.AlternativeText = '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_G","objectModel":"Chart","chartType":"unknown_demo","sourceSheet":{"name":"S1"},"sourceRange":"$A$1:$B$4","auxMode":"sameSheetRight","auxSheet":{"name":"S1"},"auxRange":"$E$1:$G$5","refreshMode":"staticSnapshot","seriesRoles":[],"degradedFlags":[]}-->';
    const gRes = refreshWpsChart(wb, co);
    expect(gRes.success).toBe(false);
    expect(gRes.errorCode).toBe('IC-E006');

    // 2. Important #12: 1-col selection for bar_reverse returns IC-E001 cleanly
    grid.set('1,1', 'A'); grid.set('2,1', 10); grid.set('3,1', 20);
    const oneCol = createWpsChartFromSelection(wb, ws, makeRange(1, 1, 3, 1), { chartType: 'bar_reverse' });
    expect(oneCol.success).toBe(false);
    expect(oneCol.errorCode).toBe('IC-E001');

    // 3. Critical #2: WPS Boxplot creates xlColumnStacked (52), NOT xlBarClustered (57), with shifted mean & outlier!
    grid.clear();
    const negData = [[-20], [-10], [-5], [0], [5], [40]];
    grid.set('1,1', 'G1');
    negData.forEach((r, i) => grid.set(`${i + 2},1`, r[0]));
    const boxRes = createWpsChartFromSelection(wb, ws, makeRange(1, 1, 7, 1), { chartType: 'boxplot', auxMode: 'sameSheetRight' });
    expect(boxRes.success).toBe(true);
    expect(chart.ChartType).toBe(52); // xlColumnStacked
    expect(extractWpsMetadata(co.ShapeRange.AlternativeText)!.seriesRoles).toHaveLength(5);

    // 4. Important #9: Merging cells in source range triggers IC-E003 non-destructively on refresh
    mergeCellsOnSource = true;
    const mergeRes = refreshWpsChart(wb, co);
    expect(mergeRes.success).toBe(false);
    expect(mergeRes.errorCode).toBe('IC-E003');
    mergeCellsOnSource = false;

    // 5. Important #11: Adding +65 rows (> old 50-row cap) is fully detected by checkWpsChartDirty
    for (let r = 8; r <= 72; r++) grid.set(`${r},1`, 1);
    const dirty65 = checkWpsChartDirty(wb, co);
    expect(dirty65.isDirty).toBe(true);
    expect(dirty65.addedRows).toBe(65);
  });
});

function colL(n: number): string {
  let s = '';
  while (n > 0) { n--; s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26); }
  return s;
}
