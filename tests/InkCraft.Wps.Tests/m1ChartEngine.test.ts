import { describe, expect, it } from 'vitest';
import {
  createWpsChartFromSelection,
  refreshWpsChart
} from '../../src/InkCraft.Wps/src/engine/wpsChartRefreshEngine';
import { captureWpsChartState, restoreWpsChartState } from '../../src/InkCraft.Wps/src/engine/wpsChartStatePreserver';
import { extractWpsMetadata } from '../../src/InkCraft.Wps/src/poc2/wpsAuxWriter';
import { restyleWpsChart } from '../../src/InkCraft.Wps/src/styling/wpsChartThemeStyler';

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

  function makeSheet(name: string, rows?: unknown[][]) {
    const grid = new Map<string, unknown>();
    const chartObjects: any[] = [];
    if (rows) rows.forEach((row, r) => row.forEach((v, c) => grid.set(`${r + 1},${c + 1}`, v)));

    const makeRange = (r1: number, c1: number, r2: number, c2: number) => ({
      Row: r1,
      Column: c1,
      Rows: { Count: r2 - r1 + 1 },
      Columns: { Count: c2 - c1 + 1 },
      Address: `$${colLetter(c1)}$${r1}:$${colLetter(c2)}$${r2}`,
      MergeCells: false,
      Interior: { Color: 0 },
      Font: { Name: '', Size: 9, Bold: false, Color: 0 },
      Borders: { Color: 0, Weight: 2 },
      HasFormula: false,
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
      UsedRange: { Left: 0, Top: 0, Width: 260, Height: 200 },
      Cells: { Item: (r: number, c: number) => ({ ...makeRange(r, c, r, c), _r: r, _c: c }) },
      Range: (a: any, b?: any) => {
        if (typeof a === 'string') {
          const m = /^\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)$/.exec(a.replace(/^.*!/, ''));
          if (m) return makeRange(Number(m[2]), letterToCol(m[1]), Number(m[4]), letterToCol(m[3]));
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
              const s: any = {
                Name: '', ChartType: 0, AxisGroup: 1, XValues: null, Values: null,
                MarkerStyle: 8, MarkerSize: 6, MarkerForegroundColor: 0, MarkerBackgroundColor: 0,
                HasDataLabels: false,
                Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1, DashStyle: 1 } },
                ErrorBars: { EndStyle: 1, Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1 } } },
                ErrorBar: () => {},
                Points: () => ({ Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } } }),
                DataLabels: () => ({ ShowValue: false, ShowRange: false, Position: 0, NumberFormat: '', Format: { TextFrame2: { TextRange: { InsertChartField: () => {}, Font: { Fill: { ForeColor: { RGB: 0 } } } } } } }),
                Delete: () => {
                  const i = seriesList.indexOf(s);
                  if (i >= 0) seriesList.splice(i, 1);
                }
              };
              return s;
            };
            const cg = { GapWidth: 150, Overlap: 0 };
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
              ChartGroups: () => cg,
              _axes: axes,
              _series: seriesList,
              _cg: cg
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
    Worksheets: {
      get Count() { return sheets.size; },
      Item: (i: number) => Array.from(sheets.values())[i - 1],
      Add: () => makeSheet(`Sheet${sheets.size + 1}`)
    }
  };
  return { wb, ws };
}

describe('M1 Dual-Host Chart Engine (All 9 M1 Charts + Refresh + Deferred Fixes)', () => {
  it('creates and refreshes Pareto, SPC (with MR ChartGroup), Gantt, Dumbbell, Tornado, Quadrant, and Lollipop', () => {
    // 1. Pareto
    {
      const { wb, ws } = createMockWb([['原因', '频次'], ['性能', 50], ['Bug', 35], ['其他', 15]]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:B4'), { chartType: 'pareto' });
      expect(res.success, res.message).toBe(true);
      const co = ws._charts[0];
      expect(co.Chart._series.length).toBe(3); // bars + cum% + 80% ref line
      expect(co.Chart.Axes(2, 2).MaximumScale).toBe(1);
      // Add row & refresh
      ws.Range('A5:B5').Value2 = [['交互', 25]];
      const ref = refreshWpsChart(wb, co);
      expect(ref.success, ref.message).toBe(true);
    }

    // 2. SPC with MR ChartGroup
    {
      const { wb, ws } = createMockWb([['序号', '实测值'], ['1', 10], ['2', 11], ['3', 10], ['4', 10], ['5', 22]]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:B6'), { chartType: 'spc', includeMrChart: true });
      expect(res.success, res.message).toBe(true);
      expect(ws._charts.length).toBe(2); // I chart + MR chart
      const m1 = extractWpsMetadata(ws._charts[0].ShapeRange.AlternativeText)!;
      const m2 = extractWpsMetadata(ws._charts[1].ShapeRange.AlternativeText)!;
      expect(m1.objectModel).toBe('ChartGroup');
      expect(m1.groupId).toBeTruthy();
      expect(m1.groupId).toBe(m2.groupId);
    }

    // 3. Gantt
    {
      const { wb, ws } = createMockWb([['任务', '开始日期', '工期'], ['设计', 46000, 4], ['开发', 46004, 8]]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:C3'), { chartType: 'gantt' });
      expect(res.success, res.message).toBe(true);
      const co = ws._charts[0];
      expect(co.Chart._series[0].Format.Fill.Visible).toBe(0); // transparentSpacer
      expect(co.Chart.Axes(1, 1).ReversePlotOrder).toBe(true);
    }

    // 4. Tornado
    {
      const { wb, ws } = createMockWb([['年龄段', '男性', '女性'], ['18-24', 30, 42], ['25-34', 65, 58]]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:C3'), { chartType: 'tornado' });
      expect(res.success, res.message).toBe(true);
      const co = ws._charts[0];
      expect(co.Chart._cg.Overlap).toBe(100);
      expect(co.Chart.Axes(2, 1).TickLabels.NumberFormat).toBe('0;0;0');
      expect(co.Chart.Axes(1, 1).TickLabelPosition).toBe(-4134); // xlTickLabelPositionLow
    }

    // 5. Dumbbell + hollow sPre preserved on restyle
    {
      const { wb, ws } = createMockWb([['区域', '前期', '后期'], ['华东', 120, 165], ['华北', 180, 145]]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:C3'), { chartType: 'dumbbell' });
      expect(res.success, res.message).toBe(true);
      const co = ws._charts[0];
      const meta = extractWpsMetadata(co.ShapeRange.AlternativeText)!;
      restyleWpsChart(co, meta, 'academic_okabe');
      expect(co.Chart._series[0].MarkerBackgroundColor).toBe(0xffffff); // hollow white fill preserved!
    }

    // 6. Quadrant
    {
      const { wb, ws } = createMockWb([['产品', '增速', '份额'], ['A', 10, 20], ['B', 30, 40], ['C', 15, 35]]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:C4'), { chartType: 'quadrant' });
      expect(res.success, res.message).toBe(true);
      expect(ws._charts[0].Chart._series.length).toBe(3); // points + V-line + H-line
    }

    // 7. Lollipop
    {
      const { wb, ws } = createMockWb([['月份', '净增'], ['一月', 40], ['二月', -15], ['三月', 25]]);
      const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:B4'), { chartType: 'lollipop' });
      expect(res.success, res.message).toBe(true);
      expect(ws._charts[0].Chart._series.length).toBe(2); // dots + labelHelper
    }
  });

  it('preserves user-deleted title (HasTitle=false) on restore and skips header row in Histogram COUNTIFS', () => {
    const { wb, ws } = createMockWb([[2026], [10], [12], [14], [16], [18]]);
    const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:A6'), { chartType: 'histogram', auxMode: 'sameSheetRight' });
    expect(res.success, res.message).toBe(true);
    // Histogram COUNTIFS must start at row 2 ($A$2:$A$6), skipping numeric header 2026 at row 1!
    const auxVals = Array.from(ws._grid.values()).filter((v) => typeof v === 'string' && v.startsWith('=COUNTIFS(')) as string[];
    expect(auxVals.length).toBeGreaterThan(0);
    expect(auxVals[0]).toContain('$A$2:$A$6');
    expect(auxVals[0]).not.toContain('$A$1:$A$6');

    // User deletes title -> capture & restore keeps HasTitle = false even if rebind sets HasTitle = true
    const co = ws._charts[0];
    co.Chart.HasTitle = false;
    const saved = captureWpsChartState(co);
    co.Chart.HasTitle = true;
    restoreWpsChartState(co, saved);
    expect(co.Chart.HasTitle).toBe(false);
  });
});
