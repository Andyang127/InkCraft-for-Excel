import { describe, expect, it } from 'vitest';
import {
  checkWpsChartDirty,
  createWpsChartFromSelection,
  refreshWpsChart
} from '../../src/InkCraft.Wps/src/engine/wpsChartRefreshEngine';
import { extractWpsMetadata } from '../../src/InkCraft.Wps/src/poc2/wpsAuxWriter';

function createStatefulMockWorkbook(initialCells: Record<string, unknown[][]>) {
  const sheets = new Map<string, any>();

  function makeSheet(name: string, seed?: unknown[][]) {
    const grid = new Map<string, unknown>();
    const formulas = new Map<string, boolean>();
    const chartObjects: any[] = [];
    const clearCalls: Array<{ r1: number; c1: number; r2: number; c2: number }> = [];
    const rebindOrder: string[] = [];

    if (seed) {
      seed.forEach((row, r) => row.forEach((val, c) => grid.set(`${r + 1},${c + 1}`, val)));
    }

    const makeRange = (r1: number, c1: number, r2: number, c2: number) => {
      const rng: any = {
        Row: r1,
        Column: c1,
        Rows: { Count: r2 - r1 + 1 },
        Columns: { Count: c2 - c1 + 1 },
        Address: `$${colLetter(c1)}$${r1}:$${colLetter(c2)}$${r2}`,
        MergeCells: false,
        Interior: { Color: 0 },
        Font: { Name: '', Size: 9, Bold: false, Color: 0 },
        Borders: { Color: 0, Weight: 2 },
        FormatConditions: { Delete: () => {}, Add: () => ({ Interior: { Color: 0 } }) },
        get HasFormula() {
          for (let r = r1; r <= r2; r++) {
            for (let c = c1; c <= c2; c++) {
              if (formulas.get(`${r},${c}`)) return true;
            }
          }
          return false;
        },
        get Value2() {
          if (r1 === r2 && c1 === c2) return grid.get(`${r1},${c1}`) ?? null;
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
            v.forEach((row, dr) => {
              if (Array.isArray(row)) {
                row.forEach((cell, dc) => grid.set(`${r1 + dr},${c1 + dc}`, cell));
              }
            });
          } else {
            grid.set(`${r1},${c1}`, v);
          }
        },
        set Formula(v: unknown) {
          if (Array.isArray(v)) {
            v.forEach((row, dr) => {
              if (Array.isArray(row)) {
                row.forEach((cell, dc) => {
                  grid.set(`${r1 + dr},${c1 + dc}`, cell);
                  formulas.set(`${r1 + dr},${c1 + dc}`, true);
                });
              }
            });
          } else {
            grid.set(`${r1},${c1}`, v);
            formulas.set(`${r1},${c1}`, true);
          }
        },
        Clear: () => {
          rebindOrder.push(`clear:${r1}-${r2}`);
          clearCalls.push({ r1, c1, r2, c2 });
          for (let r = r1; r <= r2; r++) {
            for (let c = c1; c <= c2; c++) {
              grid.delete(`${r},${c}`);
              formulas.delete(`${r},${c}`);
            }
          }
        },
        ClearContents: () => {
          rebindOrder.push(`clear:${r1}-${r2}`);
          clearCalls.push({ r1, c1, r2, c2 });
          for (let r = r1; r <= r2; r++) {
            for (let c = c1; c <= c2; c++) {
              grid.delete(`${r},${c}`);
              formulas.delete(`${r},${c}`);
            }
          }
        }
      };
      return rng;
    };

    let curName = name;
    const ws: any = {
      get Name() { return curName; },
      set Name(n: string) { sheets.delete(curName); curName = n; sheets.set(curName, ws); },
      _grid: grid,
      _formulas: formulas,
      _clearCalls: clearCalls,
      _rebindOrder: rebindOrder,
      get UsedRange() {
        return { Left: 0, Top: 0, Width: 260, Height: 200 };
      },
      Cells: {
        Item: (r: number, c: number) => {
          const cell = makeRange(r, c, r, c);
          cell._r = r;
          cell._c = c;
          return cell;
        },
        Clear: () => grid.clear()
      },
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
            const makeS = () => {
              const s: any = {
                Name: '', ChartType: 0, AxisGroup: 1, XValues: null, Values: null,
                MarkerStyle: 8, MarkerSize: 6, MarkerForegroundColor: 0, MarkerBackgroundColor: 0,
                HasDataLabels: false,
                Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } },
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
            const chart: any = {
              ChartType: 0, HasTitle: false, HasLegend: false,
              ChartTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
              ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
              PlotArea: { Format: { Fill: { Visible: 0 }, Line: { Visible: 0 } } },
              Legend: { Position: -4160, Format: { Line: { Visible: 0 }, Fill: { Visible: 0 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } }, LegendEntries: () => ({ Delete: () => {} }) },
              SetSourceData: (srcRng: any) => {
                rebindOrder.push(`rebind:${srcRng.Address}`);
                const cols = Math.max(1, (srcRng.Columns?.Count ?? 2) - 1);
                seriesList.length = 0;
                for (let i = 0; i < cols; i++) seriesList.push(makeS());
              },
              SeriesCollection: (i?: number) => {
                if (typeof i === 'number') return seriesList[i - 1];
                return {
                  Count: seriesList.length,
                  NewSeries: () => {
                    const s = makeS();
                    seriesList.push(s);
                    rebindOrder.push(`newSeries:${seriesList.length}`);
                    return s;
                  }
                };
              },
              ChartGroups: () => ({ GapWidth: 0, Overlap: 0, FirstSliceAngle: 0, DoughnutHoleSize: 50 }),
              Axes: () => ({ ReversePlotOrder: false, TickLabelPosition: 4, MinimumScale: 0, MaximumScale: 100, MajorTickMark: -4142, MinorTickMark: -4142, HasMajorGridlines: false, TickLabels: { NumberFormat: '', Font: {} }, Format: { Line: { ForeColor: {} } }, MajorGridlines: { Format: { Line: { ForeColor: {} } } } })
            };
            const co = {
              Left: left, Top: top, Width: width, Height: height,
              Chart: chart,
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
    sheets.set(curName, ws);
    return ws;
  }

  Object.entries(initialCells).forEach(([k, v]) => makeSheet(k, v));

  return {
    Worksheets: {
      get Count() { return sheets.size; },
      Item: (x: number | string) => (typeof x === 'string' ? sheets.get(x) : Array.from(sheets.values())[x - 1]),
      Add: () => makeSheet(`Sheet${sheets.size + 1}`)
    },
    Names: { Add: () => {} },
    _sheets: sheets
  };
}

function colLetter(n: number): string {
  let s = '';
  while (n > 0) {
    n--;
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26);
  }
  return s;
}

function letterToCol(s: string): number {
  let n = 0;
  for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

describe('Task 5: Transactional Refresh & Selection Creation Engine (TS)', () => {
  it('creates chart from user selection, detects dirty +3 row expansion with collision relocation, preserves user title/bounds', () => {
    const wb = createStatefulMockWorkbook({
      Sales: [
        ['区域', '销售额'],
        ['华东', 12000000],
        ['华南', 9500000],
        ['华北', 7400000]
      ]
    });
    const ws = wb.Worksheets.Item('Sales');
    const created = createWpsChartFromSelection(wb, ws, ws.Range('A1:B4'), {
      chartType: 'bar_reverse',
      themeId: 'academic_okabe',
      canvasPreset: 'ppt_widescreen',
      auxMode: 'sameSheetRight'
    });

    expect(created.success).toBe(true);
    const co = ws.ChartObjects(1);
    expect(co.Width).toBe(560);
    expect(co.Height).toBe(315);

    // User customizes chart title & moves position
    co.Left = 610;
    co.Top = 44;
    co.Chart.ChartTitle.Text = '老板定制销售排行';

    // User adds 3 contiguous rows to A5:B7 AND places a formula blocking right below old aux!
    ws._grid.set('5,1', '西南'); ws._grid.set('5,2', 6200000);
    ws._grid.set('6,1', '西北'); ws._grid.set('6,2', 5100000);
    ws._grid.set('7,1', '东北'); ws._grid.set('7,2', 4800000);
    const oldMeta = extractWpsMetadata(co.ShapeRange.AlternativeText)!;
    expect(oldMeta.sourceRows).toBe(4);
    // Block cell directly below old aux block with a formula returning ""
    const oldAuxRng = ws.Range(oldMeta.auxRange);
    ws._grid.set(`${oldAuxRng.Row + oldAuxRng.Rows.Count},${oldAuxRng.Column}`, '');
    ws._formulas.set(`${oldAuxRng.Row + oldAuxRng.Rows.Count},${oldAuxRng.Column}`, true);

    const dirty = checkWpsChartDirty(wb, co);
    expect(dirty.isDirty).toBe(true);
    expect(dirty.addedRows).toBe(3);

    const refreshed = refreshWpsChart(wb, co);
    expect(refreshed.success).toBe(true);

    // Preserved user bounds & title!
    expect(co.Left).toBe(610);
    expect(co.Top).toBe(44);
    expect(co.Chart.ChartTitle.Text).toBe('老板定制销售排行');

    // Protected the blocking formula cell & relocated cleanly
    expect(ws._formulas.get(`${oldAuxRng.Row + oldAuxRng.Rows.Count},${oldAuxRng.Column}`)).toBe(true);
    const newMeta = extractWpsMetadata(co.ShapeRange.AlternativeText)!;
    expect(newMeta.sourceRows).toBe(7);
    expect(newMeta.sourceFingerprint).not.toBe(oldMeta.sourceFingerprint);
  });

  it('shrinks cleanly, clears tail AFTER rebind, and aborts non-destructively when source becomes degenerate', () => {
    const wb = createStatefulMockWorkbook({
      Sales: [
        ['区域', '销售额'],
        ['华东', 12000000],
        ['华南', 9500000],
        ['华北', 7400000],
        ['西南', 6200000],
        ['西北', 5100000]
      ]
    });
    const ws = wb.Worksheets.Item('Sales');
    const created = createWpsChartFromSelection(wb, ws, ws.Range('A1:B6'), {
      chartType: 'bar_reverse',
      themeId: 'ink_blue_orange',
      auxMode: 'sameSheetRight'
    });
    expect(created.success).toBe(true);
    const co = ws.ChartObjects(1);
    const meta1 = extractWpsMetadata(co.ShapeRange.AlternativeText)!;

    // Shrink by deleting rows 5 & 6
    ws._grid.delete('5,1'); ws._grid.delete('5,2');
    ws._grid.delete('6,1'); ws._grid.delete('6,2');
    ws._rebindOrder.length = 0;

    const shrinkRes = refreshWpsChart(wb, co);
    expect(shrinkRes.success).toBe(true);
    // Rebind MUST happen BEFORE tail clear so zero ghost zeros flash/linger
    const firstRebind = ws._rebindOrder.findIndex((x: string) => x.startsWith('rebind:'));
    const firstClear = ws._rebindOrder.findIndex((x: string) => x.startsWith('clear:'));
    expect(firstRebind).toBeGreaterThanOrEqual(0);
    expect(firstClear).toBeGreaterThan(firstRebind);
    expect(extractWpsMetadata(co.ShapeRange.AlternativeText)!.sourceRows).toBe(4);

    // Now corrupt source to degenerate 1 data row -> must fail IC-E011 non-destructively!
    ws._grid.set('3,2', '#N/A');
    ws._grid.set('4,2', 'BAD_TEXT');
    const metaBeforeFail = co.ShapeRange.AlternativeText;
    const failRes = refreshWpsChart(wb, co);
    expect(failRes.success).toBe(false);
    expect(failRes.errorCode).toBe('IC-E011');
    expect(co.ShapeRange.AlternativeText).toBe(metaBeforeFail);
  });
});
