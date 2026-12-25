import { describe, expect, it } from 'vitest';
import { designTokens } from '../../src/InkCraft.Wps/src/design/designTokens';
import {
  createWpsChartFromSelection,
  refreshWpsChart
} from '../../src/InkCraft.Wps/src/engine/wpsChartRefreshEngine';
import { extractWpsMetadata } from '../../src/InkCraft.Wps/src/poc2/wpsAuxWriter';

function colLetter(c: number): string {
  let n = c;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function letterToCol(s: string): number {
  let n = 0;
  for (let i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
  return n;
}

function createMockWb(seed: unknown[][]) {
  const sheets = new Map<string, any>();
  const definedNames = new Map<string, string>();

  function makeSheet(name: string, rows?: unknown[][]) {
    const grid = new Map<string, unknown>();
    const chartObjects: any[] = [];
    const formatConditions: any[] = [];
    const rowHeights = new Map<number, number>();
    const colWidths = new Map<number, number>();
    if (rows) rows.forEach((row, r) => row.forEach((v, c) => grid.set(`${r + 1},${c + 1}`, v)));

    const makeRange = (r1: number, c1: number, r2: number, c2: number) => ({
      Row: r1,
      Column: c1,
      Rows: {
        Count: r2 - r1 + 1,
        set RowHeight(h: number) {
          for (let r = r1; r <= r2; r++) rowHeights.set(r, h);
        }
      },
      Columns: {
        Count: c2 - c1 + 1,
        set ColumnWidth(w: number) {
          for (let c = c1; c <= c2; c++) colWidths.set(c, w);
        }
      },
      Address: `$${colLetter(c1)}$${r1}:$${colLetter(c2)}$${r2}`,
      MergeCells: false,
      NumberFormat: '',
      Interior: { Color: 0 },
      Font: { Name: '', Size: 9, Bold: false, Color: 0 },
      Borders: { Color: 0, Weight: 2, LineStyle: 1 },
      HasFormula: false,
      FormatConditions: {
        Delete: () => { formatConditions.length = 0; },
        Add: (type: number, op: number, formula1: string) => {
          const fc = { type, op, formula1, range: `${r1},${c1}:${r2},${c2}`, Interior: { Color: 0 }, Font: { Color: 0 } };
          formatConditions.push(fc);
          return fc;
        }
      },
      get Value2() {
        if (r1 === r2 && c1 === c2) return grid.get(`${r1},${c1}`) ?? null;
        const out: unknown[][] = [];
        for (let r = r1; r <= r2; r++) {
          const line: unknown[] = [];
          for (let c = c1; c <= c2; c++) line.push(grid.get(`${r},${c}`) ?? null);
          out.push(line);
        }
        return out;
      },
      set Value2(v: unknown) {
        if (Array.isArray(v)) {
          v.forEach((row, dr) => {
            if (Array.isArray(row)) row.forEach((cell, dc) => grid.set(`${r1 + dr},${c1 + dc}`, cell));
          });
        } else {
          grid.set(`${r1},${c1}`, v);
        }
      },
      set Formula(v: unknown) {
        if (Array.isArray(v)) {
          v.forEach((row, dr) => {
            if (Array.isArray(row)) row.forEach((cell, dc) => grid.set(`${r1 + dr},${c1 + dc}`, cell));
          });
        } else {
          grid.set(`${r1},${c1}`, v);
        }
      },
      Clear: () => {
        for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) grid.delete(`${r},${c}`);
      },
      ClearContents: () => {
        for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) grid.delete(`${r},${c}`);
      }
    });

    let curName = name;
    const ws: any = {
      get Name() { return curName; },
      set Name(n: string) { sheets.delete(curName); curName = n; sheets.set(curName, ws); },
      _grid: grid,
      _charts: chartObjects,
      _formatConditions: formatConditions,
      _rowHeights: rowHeights,
      _colWidths: colWidths,
      get UsedRange() {
        let maxR = 1;
        let maxC = 1;
        for (const k of grid.keys()) {
          const [r, c] = k.split(',').map(Number);
          if (r > maxR) maxR = r;
          if (c > maxC) maxC = c;
        }
        return {
          Row: 1,
          Column: 1,
          Rows: { Count: maxR },
          Columns: { Count: maxC },
          Left: 0,
          Top: 0,
          Width: maxC * 64,
          Height: maxR * 20
        };
      },
      Cells: { Item: (r: number, c: number) => ({ ...makeRange(r, c, r, c), _r: r, _c: c }) },
      Range: (a: any, b?: any) => {
        if (typeof a === 'string') {
          const clean = a.replace(/^.*!/, '');
          const m = /^\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/.exec(clean);
          if (m) return makeRange(Number(m[2]), letterToCol(m[1]), Number(m[4]), letterToCol(m[3]));
          const single = /^\$?([A-Z]+)\$?(\d+)$/.exec(clean);
          if (single) {
            const r = Number(single[2]);
            const c = letterToCol(single[1]);
            return makeRange(r, c, r, c);
          }
          return makeRange(1, 1, 1, 1);
        }
        return makeRange(a._r, a._c, b._r, b._c);
      },
      ChartObjects: (idx?: number) => {
        if (typeof idx === 'number') return chartObjects[idx - 1];
        return {
          Count: chartObjects.length,
          Add: (left: number, top: number, width: number, height: number) => {
            const seriesList: any[] = [];
            const axes = new Map<string, any>();
            const getAxis = (t: number, g = 1) => {
              const k = `${t}:${g}`;
              if (!axes.has(k)) {
                axes.set(k, {
                  HasMajorGridlines: false,
                  HasTitle: false,
                  ReversePlotOrder: false,
                  TickLabelPosition: 0,
                  MinimumScale: undefined,
                  MaximumScale: undefined,
                  CrossesAt: undefined,
                  AxisTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
                  MajorGridlines: { Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1, DashStyle: 1 } } },
                  Format: { Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } },
                  TickLabels: { NumberFormat: '', Font: { Name: '', Size: 9, Color: 0 } }
                });
              }
              return axes.get(k);
            };
            const makeS = () => {
              const pts = new Map<number, any>();
              const s: any = {
                Name: '', ChartType: 0, AxisGroup: 1, XValues: null, Values: null,
                MarkerStyle: 8, MarkerSize: 6, MarkerForegroundColor: 0, MarkerBackgroundColor: 0,
                HasDataLabels: false,
                _errorBarCalls: [] as any[],
                ErrorBars: { EndStyle: 0, Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1 } } },
                ErrorBar: (...args: any[]) => {
                  s._errorBarCalls.push(args);
                },
                Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1, DashStyle: 1 } },
                Points: (idx: number) => {
                  if (!pts.has(idx)) {
                    pts.set(idx, { Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } } });
                  }
                  return pts.get(idx);
                },
                _points: pts,
                DataLabels: () => ({ ShowValue: false, ShowSeriesName: false, ShowRange: false, Position: 0, NumberFormat: '', Format: { TextFrame2: { TextRange: { InsertChartField: () => {}, Font: { Fill: { ForeColor: { RGB: 0 } } } } } } }),
                Delete: () => {
                  const i = seriesList.indexOf(s);
                  if (i >= 0) seriesList.splice(i, 1);
                }
              };
              return s;
            };
            const cgs = new Map<number, any>();
            const getCg = (idx = 1) => {
              if (!cgs.has(idx)) cgs.set(idx, { GapWidth: 150, Overlap: 0, FirstSliceAngle: 0, DoughnutHoleSize: 50 });
              return cgs.get(idx);
            };
            const ch: any = {
              ChartType: 0, HasTitle: false, HasLegend: false,
              ChartTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
              ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
              PlotArea: { Format: { Fill: { Visible: 0 }, Line: { Visible: 0 } } },
              Legend: { Position: -4160, Format: { Line: { Visible: 0 }, Fill: { Visible: 0 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } }, LegendEntries: () => ({ Delete: () => {} }) },
              SetSourceData: (srcRng: any) => {
                seriesList.length = 0;
                const cols = Math.max(1, Number(srcRng.Columns.Count) - 1);
                for (let i = 0; i < cols; i++) seriesList.push(makeS());
              },
              SeriesCollection: (i?: number) => {
                if (typeof i === 'number') return seriesList[i - 1];
                return { get Count() { return seriesList.length; }, NewSeries: () => { const s = makeS(); seriesList.push(s); return s; } };
              },
              Axes: (t: number, g = 1) => getAxis(t, g),
              ChartGroups: (idx = 1) => getCg(idx),
              _axes: axes,
              _series: seriesList,
              _cgs: cgs
            };
            const co: any = {
              Left: left, Top: top, Width: width, Height: height,
              Chart: ch,
              ShapeRange: { AlternativeText: '' },
              Delete: () => {
                const i = chartObjects.indexOf(co);
                if (i >= 0) chartObjects.splice(i, 1);
              }
            };
            chartObjects.push(co);
            return co;
          }
        };
      }
    };
    sheets.set(name, ws);
    return ws;
  }

  const ws = makeSheet('Data', seed);
  const wb: any = {
    _names: definedNames,
    Names: {
      Add: (name: string, refersTo: string) => {
        definedNames.set(name, refersTo);
        return { Name: name, RefersTo: refersTo };
      }
    },
    Worksheets: {
      get Count() { return sheets.size; },
      Item: (i: number) => Array.from(sheets.values())[i - 1],
      Add: () => makeSheet(`Sheet${sheets.size + 1}`)
    }
  };
  return { wb, ws, sheets };
}

describe('M2 Dual-Host Chart Binders (Slope, Step, Bullet, Gauge, Waffle, Panel)', () => {
  it('binds Slope with semantic rise/fall/flat colors and Step with 2n-1 vertices for hv and vh', () => {
    // 1. Slope
    {
      const { wb, ws } = createMockWb([
        ['区域', '2025', '2026'],
        ['华东', 120, 165],
        ['华北', 180, 145],
        ['华南', 100, 100]
      ]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:C4'), { chartType: 'slope' });
      expect(res.success, res.message).toBe(true);
      const co = ws._charts[0];
      expect(co.Chart._series.length).toBe(3);
      // Up, down, flat have distinct colors
      const cUp = co.Chart._series[0].Format.Line.ForeColor.RGB;
      const cDown = co.Chart._series[1].Format.Line.ForeColor.RGB;
      const cFlat = co.Chart._series[2].Format.Line.ForeColor.RGB;
      expect(cUp).not.toBe(cDown);
      expect(cDown).not.toBe(cFlat);
      // Supports refresh
      ws.Range('A5:C5').Value2 = [['西南', 90, 110]];
      const ref = refreshWpsChart(wb, co);
      expect(ref.success, ref.message).toBe(true);
      expect(co.Chart._series.length).toBe(4);
    }

    // 2. Step (hv default vs vh step-before)
    for (const mode of ['step-after', 'step-before'] as const) {
      const { wb, ws } = createMockWb([
        ['档位', '电价'],
        [1, 10],
        [2, 25],
        [4, 15]
      ]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:B4'), {
        chartType: 'step',
        stepMode: mode,
        auxMode: 'sameSheetRight'
      });
      expect(res.success, res.message).toBe(true);
      const co = ws._charts[0];
      expect(co.Chart._series.length).toBe(1);
      // 3 points => 2*3 - 1 = 5 expanded vertices in aux Values range
      expect(co.Chart._series[0].Values.Rows.Count).toBe(5);
    }
  });

  it('binds Bullet with live =MAX(0,...) formulas & thresholdBand roles, and Gauge with boundary clamp + IC-W001', () => {
    // 3. Bullet
    {
      const { wb, ws } = createMockWb([
        ['指标', '实际值', '目标值', '差', '中', '优'],
        ['营收(百万)', 82, 90, 60, 85, 100],
        ['毛利率', 48, 55, 35, 50, 70]
      ]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:F3'), {
        chartType: 'bullet',
        auxMode: 'sameSheetRight'
      });
      expect(res.success, res.message).toBe(true);
      const co = ws._charts[0];
      const meta = extractWpsMetadata(co.ShapeRange.AlternativeText)!;
      expect(meta.refreshMode).toBe('liveFormula');
      expect(meta.seriesRoles.filter((r) => r.role === 'thresholdBand')).toHaveLength(3);
      const formulas = Array.from(ws._grid.values()).filter(
        (v) => typeof v === 'string' && v.startsWith('=MAX(0,')
      ) as string[];
      expect(formulas.length).toBeGreaterThanOrEqual(6);
      expect(co.Chart.Axes(2, 1).MaximumScale).toBe(100);
      expect(co.Chart.Axes(2, 2).MaximumScale).toBe(100);
    }

    // 4. Gauge boundary clamp >100% triggers IC-W001
    {
      const { wb, ws } = createMockWb([
        ['指标', '当前值', '最小值', '最大值', '低阈', '高阈'],
        ['达成率', 125, 0, 100, 60, 85]
      ]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:F2'), { chartType: 'gauge' });
      expect(res.success, res.message).toBe(true);
      expect(res.warnings?.some((w) => w.includes('钳位'))).toBe(true);
      const co = ws._charts[0];
      expect(co.Chart._series.length).toBe(2);
      expect(co.Chart.ChartGroups(1).FirstSliceAngle).toBe(270);
    }
  });

  it('places Waffle RangeVisual safely (dedicated _InkCraft_Data or >=2 rows below UsedRange) with _InkCraft_Range_<id> and locks Panel ChartGroup scales', () => {
    // 5a. Waffle on dedicatedSheet
    {
      const { wb, ws, sheets } = createMockWb([['完成率'], [0.73]]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:A2'), {
        chartType: 'waffle',
        auxMode: 'dedicatedSheet'
      });
      expect(res.success, res.message).toBe(true);
      expect(sheets.has('_InkCraft_Data')).toBe(true);
      const rangeNames = Array.from(wb._names.keys() as Iterable<string>).filter((k) => k.startsWith('_InkCraft_Range_'));
      expect(rangeNames.length).toBe(1);
    }

    // 5b. Waffle on same-sheet MUST land >= 2 blank rows below UsedRange (never beside user rows)
    {
      const { wb, ws } = createMockWb([
        ['指标', '完成率'],
        ['季度目标', 0.64],
        ['备注行', 0.5]
      ]);
      const usedBottomBefore = ws.UsedRange.Rows.Count; // 3
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:B2'), {
        chartType: 'waffle',
        auxMode: 'sameSheetRight'
      });
      expect(res.success, res.message).toBe(true);
      const rangeName = Array.from(wb._names.keys() as Iterable<string>).find((k) => k.startsWith('_InkCraft_Range_'))!;
      expect(rangeName).toBeTruthy();
      const refers = wb._names.get(rangeName)!;
      // Row number in refersTo (e.g. ='Data'!$A$6:$J$16) must be >= usedBottomBefore + 3 (at least 2 blank rows gap)
      const rowMatch = /\$(\d+):/.exec(refers);
      expect(rowMatch).not.toBeNull();
      expect(Number(rowMatch![1])).toBeGreaterThanOrEqual(usedBottomBefore + 3);
      // User rows 1..3 must never have square row heights overwritten
      expect(ws._rowHeights.has(1)).toBe(false);
      expect(ws._rowHeights.has(2)).toBe(false);
      expect(ws._rowHeights.has(3)).toBe(false);
    }

    // 6. Panel ChartGroup with locked global Y and X bounds across all subcharts
    {
      const { wb, ws } = createMockWb([
        ['月份', '华东', '华北', '华南'],
        [1, 10, 40, 20],
        [2, 25, 80, 35],
        [3, 18, 60, 50]
      ]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:D4'), { chartType: 'panel' });
      expect(res.success, res.message).toBe(true);
      expect(ws._charts.length).toBe(3);
      const metas = ws._charts.map((co: any) => extractWpsMetadata(co.ShapeRange.AlternativeText)!);
      const gid = metas[0].groupId;
      expect(gid).toBeTruthy();
      for (let i = 0; i < 3; i++) {
        expect(metas[i].objectModel).toBe('ChartGroup');
        expect(metas[i].groupId).toBe(gid);
        expect(metas[i].memberIds).toHaveLength(3);
        expect(ws._charts[i].Chart.Axes(2, 1).MinimumScale).toBe(10);
        expect(ws._charts[i].Chart.Axes(2, 1).MaximumScale).toBe(80);
        expect(ws._charts[i].Chart.Axes(1, 1).MinimumScale).toBe(1);
        expect(ws._charts[i].Chart.Axes(1, 1).MaximumScale).toBe(3);
      }
    }
  });

  it('uses DesignTokens Fluent Light semantic palette and adaptive Bullet ErrorBar width on [0, 0.1] ratio KPIs', () => {
    // Slope uses DesignTokens semantic BGRs (not legacy Matplotlib green/red)
    {
      const { wb, ws } = createMockWb([
        ['区域', '2025', '2026'],
        ['华东', 100, 140],
        ['华北', 140, 110],
        ['华南', 100, 100]
      ]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:C4'), { chartType: 'slope' });
      expect(res.success).toBe(true);
      const ch = ws._charts[0].Chart;
      expect(ch._series[0].Format.Line.ForeColor.RGB).toBe(designTokens.semanticBgr.slopeUp);
      expect(ch._series[1].Format.Line.ForeColor.RGB).toBe(designTokens.semanticBgr.slopeDown);
      expect(ch._series[2].Format.Line.ForeColor.RGB).toBe(designTokens.semanticBgr.slopeFlat);
      expect(ch.Axes(2, 1).MajorGridlines.Format.Line.ForeColor.RGB).toBe(designTokens.chartChromeBgr.gridline);
      expect(ch.Axes(2, 1).MajorGridlines.Format.Line.Weight).toBeCloseTo(designTokens.chartChrome.gridlineWeightPt, 4);
    }

    // Bullet on [0, 0.1] ratio KPI uses adaptive cap width (0.00001) and DesignTokens band/target colors
    {
      const { wb, ws } = createMockWb([
        ['指标', '实际值', '目标值', '差', '中', '优'],
        ['转化率', 0.068, 0.075, 0.04, 0.07, 0.1]
      ]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:F2'), { chartType: 'bullet' });
      expect(res.success).toBe(true);
      const ch = ws._charts[0].Chart;
      expect(ch._series[0].Format.Fill.ForeColor.RGB).toBe(designTokens.semanticBgr.bulletBand1);
      expect(ch._series[1].Format.Fill.ForeColor.RGB).toBe(designTokens.semanticBgr.bulletBand2);
      expect(ch._series[2].Format.Fill.ForeColor.RGB).toBe(designTokens.semanticBgr.bulletBand3);
      const tgtSeries = ch._series[4];
      expect(tgtSeries._errorBarCalls.length).toBe(1);
      const capWidth = Number(tgtSeries._errorBarCalls[0][3]);
      expect(capWidth).toBeCloseTo(0.00001, 7);
      expect(tgtSeries.ErrorBars.Format.Line.ForeColor.RGB).toBe(designTokens.semanticBgr.bulletTarget);
    }

    // Gauge uses calibrated soft Fluent semantic bands & slate needle
    {
      const { wb, ws } = createMockWb([
        ['指标', '当前值', '最小值', '最大值', '低阈', '高阈'],
        ['达成率', 78, 0, 100, 60, 85]
      ]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:F2'), { chartType: 'gauge' });
      expect(res.success).toBe(true);
      const ch = ws._charts[0].Chart;
      expect(ch._series[0].Points(1).Format.Fill.ForeColor.RGB).toBe(designTokens.semanticBgr.gaugeBand1);
      expect(ch._series[0].Points(2).Format.Fill.ForeColor.RGB).toBe(designTokens.semanticBgr.gaugeBand2);
      expect(ch._series[0].Points(3).Format.Fill.ForeColor.RGB).toBe(designTokens.semanticBgr.gaugeBand3);
      expect(ch._series[1].Points(2).Format.Fill.ForeColor.RGB).toBe(designTokens.semanticBgr.gaugeNeedle);
    }
  });

  it('hardening: clamps whole-column selections, filters hidden rows when includeHiddenRows=false, honors custom font/dataLabel prefs, and localizes feedback names', async () => {
    const { StyleSnapshotStore } = await import('../../src/InkCraft.Wps/src/styling/styleSnapshotStore');
    const store = new StyleSnapshotStore(20);
    for (let i = 1; i <= 8; i++) store.put(`wb|s|c${i}|Chart`, { seriesColors: [] });
    store.setCapacity(5);
    expect(store.size).toBe(5);
    expect(store.get('wb|s|c1|Chart')).toBeUndefined();
    expect(store.get('wb|s|c8|Chart')).toBeDefined();

    const { clampSelectionToUsedRange } = await import('../../src/InkCraft.Wps/src/data/dynamicRangeExpander');
    const clamped = clampSelectionToUsedRange(
      { startRow: 1, startCol: 1, rows: 1048576, cols: 2 },
      { startRow: 1, startCol: 1, rows: 18, cols: 5 }
    );
    expect(clamped).toEqual({ startRow: 1, startCol: 1, rows: 18, cols: 2 });

    const { applyWpsRenderPreferences, getPrimaryZhFont } = await import('../../src/InkCraft.Wps/src/styling/wpsChartThemeStyler');
    applyWpsRenderPreferences({ fontFamily: '等线', autoPolish: true, showDataLabels: false });
    expect(getPrimaryZhFont()).toBe('等线');

    const { wb, ws } = createMockWb([
      ['区域', '2025', '2026'],
      ['华东', 100, 140],
      ['隐藏大区', 999, 10],
      ['华南', 110, 125]
    ]);
    ws.Rows = { Item: (r: number) => ({ Hidden: r === 3 }) };
    const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:C4'), {
      chartType: 'slope',
      includeHiddenRows: false
    });
    expect(res.success, res.message).toBe(true);
    expect(res.message).toContain('坡度图');
    expect(res.message).not.toContain('「slope」');
    // Hidden row 3 excluded -> only 2 series (华东, 华南), NOT 3!
    expect(ws._charts[0].Chart._series.length).toBe(2);
    // Data labels preference=false respected
    expect(ws._charts[0].Chart._series[0].HasDataLabels).toBe(false);

    // Restore defaults for other tests
    applyWpsRenderPreferences({ fontFamily: 'Microsoft YaHei UI', autoPolish: true, showDataLabels: true });
  });
});
