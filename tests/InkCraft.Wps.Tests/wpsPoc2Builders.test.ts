import { describe, expect, it } from 'vitest';
import { allocateAndWriteWpsAux, type WpsWorkbookLike } from '../../src/InkCraft.Wps/src/poc2/wpsAuxWriter';
import { buildWpsPoc2DemoSheet } from '../../src/InkCraft.Wps/src/poc2/poc2StatsBuilder';
import { buildWpsPoc3DemoSheet } from '../../src/InkCraft.Wps/src/poc2/poc3PrimitivesBuilder';
import { buildWpsPoc8DemoSheets } from '../../src/InkCraft.Wps/src/poc2/poc8DerivedBuilder';
import { calculateMekko } from '../../src/InkCraft.Wps/src/charts/mekko';

interface MockRangeRecord {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  value2Writes: number;
  formulaWrites: number;
}

function createMockWpsWorkbook(options: { throwOnCustomErrorBar?: boolean; prefillCells?: Array<{ sheet: string; r: number; c: number; v: unknown }> } = {}) {
  const sheets = new Map<string, any>();
  const names = new Map<string, { Name: string; RefersTo: unknown }>();
  const rangeWriteLog: Array<{ sheet: string; r1: number; c1: number; r2: number; c2: number; kind: 'Value2' | 'Formula'; rows: number; cols: number }> = [];
  const createdCharts: Array<{ sheet: string; chart: any; shapeAltText: string }> = [];

  function makeSheet(name: string) {
    const grid = new Map<string, unknown>();
    const chartObjects: any[] = [];
    const formatConditionsLog: Array<{ type: number; op: number; formula1: unknown }> = [];

    for (const pf of options.prefillCells ?? []) {
      if (pf.sheet === name) {
        grid.set(`${pf.r},${pf.c}`, pf.v);
      }
    }

    const makeRange = (r1: number, c1: number, r2: number, c2: number) => {
      const addr = `$R${r1}C${c1}:$R${r2}C${c2}`;
      const rng: any = {
        Address: addr,
        MergeCells: false,
        HasFormula: false,
        RowHeight: 15,
        ColumnWidth: 8.43,
        NumberFormat: 'General',
        Interior: { Color: 0 },
        Font: { Size: 11, Color: 0 },
        Borders: { Color: 0, Weight: 2 },
        FormatConditions: {
          Delete: () => {},
          Add: (type: number, op: number, formula1: unknown) => {
            formatConditionsLog.push({ type, op, formula1 });
            return { Interior: { Color: 0 } };
          }
        },
        get Value2() {
          const rows = r2 - r1 + 1;
          const cols = c2 - c1 + 1;
          if (rows === 1 && cols === 1) {
            return grid.get(`${r1},${c1}`) ?? null;
          }
          const out: unknown[][] = [];
          for (let r = r1; r <= r2; r++) {
            const rowArr: unknown[] = [];
            for (let c = c1; c <= c2; c++) {
              rowArr.push(grid.get(`${r},${c}`) ?? null);
            }
            out.push(rowArr);
          }
          return out;
        },
        set Value2(val: unknown) {
          const rows = r2 - r1 + 1;
          const cols = c2 - c1 + 1;
          rangeWriteLog.push({ sheet: ws.Name, r1, c1, r2, c2, kind: 'Value2', rows, cols });
          if (Array.isArray(val)) {
            for (let dr = 0; dr < val.length; dr++) {
              const rowVal = val[dr];
              if (Array.isArray(rowVal)) {
                for (let dc = 0; dc < rowVal.length; dc++) {
                  grid.set(`${r1 + dr},${c1 + dc}`, rowVal[dc]);
                }
              }
            }
          } else {
            grid.set(`${r1},${c1}`, val);
          }
        },
        set Formula(val: unknown) {
          const rows = r2 - r1 + 1;
          const cols = c2 - c1 + 1;
          rangeWriteLog.push({ sheet: ws.Name, r1, c1, r2, c2, kind: 'Formula', rows, cols });
          if (Array.isArray(val)) {
            for (let dr = 0; dr < val.length; dr++) {
              const rowVal = val[dr];
              if (Array.isArray(rowVal)) {
                for (let dc = 0; dc < rowVal.length; dc++) {
                  grid.set(`${r1 + dr},${c1 + dc}`, rowVal[dc]);
                }
              }
            }
          } else {
            grid.set(`${r1},${c1}`, val);
          }
        }
      };
      rng.Address = addr;
      return rng;
    };

    const makeSeries = () => {
      const points = new Map<number, any>();
      const s: any = {
        Name: '',
        ChartType: 0,
        AxisGroup: 1,
        XValues: null,
        Values: null,
        MarkerStyle: 0,
        MarkerForegroundColor: 0,
        MarkerBackgroundColor: 0,
        HasDataLabels: false,
        HasErrorBars: false,
        Format: {
          Fill: { Visible: 1, ForeColor: { RGB: 0 } },
          Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 }
        },
        DataLabels: () => ({
          ShowValue: false,
          ShowRange: false,
          Format: { TextFrame2: { TextRange: { InsertChartField: () => {} } } }
        }),
        ErrorBars: {
          EndStyle: 1,
          Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1 } }
        },
        Points: (idx: number) => {
          if (!points.has(idx)) {
            points.set(idx, { Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 } } } });
          }
          return points.get(idx);
        },
        ErrorBar: (_dir: number, _inc: number, type: number, _amount: unknown, _minus: unknown) => {
          if (options.throwOnCustomErrorBar && type === -4114) {
            throw new Error('WPS custom range-ref ErrorBar unsupported');
          }
        }
      };
      return s;
    };

    const ws: any = {
      Name: name,
      _grid: grid,
      _formatConditionsLog: formatConditionsLog,
      Cells: {
        Item: (r: number, c: number) => makeRange(r, c, r, c),
        Clear: () => grid.clear()
      },
      Range: (a: any, b?: any) => {
        if (typeof a === 'string') {
          return makeRange(1, 1, 1, 1);
        }
        return makeRange(a._r, a._c, b._r, b._c);
      },
      ChartObjects: (idx?: number) => {
        if (typeof idx === 'number') {
          return chartObjects[idx - 1];
        }
        return {
          Count: chartObjects.length,
          Add: (left: number, top: number, width: number, height: number) => {
            const seriesList: any[] = [];
            const axes = new Map<string, any>();
            const chartGroups = new Map<number, any>();
            const chart: any = {
              ChartType: 0,
              HasTitle: false,
              HasLegend: true,
              ChartTitle: { Text: '' },
              SetSourceData: (srcRng: any, _plotBy?: number) => {
                // Simulate series count from columns - 1
                const match = /C(\d+):\$R\d+C(\d+)/.exec(srcRng.Address ?? '');
                const colCount = match ? Number(match[2]) - Number(match[1]) : 1;
                seriesList.length = 0;
                for (let i = 0; i < Math.max(1, colCount); i++) {
                  seriesList.push(makeSeries());
                }
              },
              SeriesCollection: (sIdx?: number) => {
                if (typeof sIdx === 'number') {
                  while (seriesList.length < sIdx) seriesList.push(makeSeries());
                  return seriesList[sIdx - 1];
                }
                return {
                  Count: seriesList.length,
                  NewSeries: () => {
                    const s = makeSeries();
                    seriesList.push(s);
                    return s;
                  }
                };
              },
              ChartGroups: (gIdx: number) => {
                if (!chartGroups.has(gIdx)) {
                  chartGroups.set(gIdx, { GapWidth: 150, Overlap: 0, FirstSliceAngle: 0, DoughnutHoleSize: 50 });
                }
                return chartGroups.get(gIdx);
              },
              Axes: (type: number, group = 1) => {
                const key = `${type}:${group}`;
                if (!axes.has(key)) {
                  axes.set(key, {
                    ReversePlotOrder: false,
                    TickLabelPosition: 4,
                    MinimumScale: 0,
                    MaximumScale: 100,
                    TickLabels: { NumberFormat: 'General' }
                  });
                }
                return axes.get(key);
              },
              _seriesList: seriesList,
              _axes: axes
            };
            const shapeRange = { AlternativeText: '' };
            const co: any = {
              Left: left,
              Top: top,
              Width: width,
              Height: height,
              Chart: chart,
              ShapeRange: shapeRange,
              Delete: () => {
                const i = chartObjects.indexOf(co);
                if (i >= 0) chartObjects.splice(i, 1);
              }
            };
            chartObjects.push(co);
            createdCharts.push({
              sheet: ws.Name,
              chart,
              get shapeAltText() {
                return shapeRange.AlternativeText;
              }
            });
            return co;
          }
        };
      }
    };

    // Attach cell coordinate markers so ws.Range(ws.Cells.Item(r1,c1), ws.Cells.Item(r2,c2)) works
    const origItem = ws.Cells.Item;
    ws.Cells.Item = (r: number, c: number) => {
      const cell = origItem(r, c);
      cell._r = r;
      cell._c = c;
      return cell;
    };

    sheets.set(name, ws);
    return ws;
  }

  const wb: WpsWorkbookLike & { _sheets: Map<string, any>; _names: Map<string, any>; _rangeWriteLog: typeof rangeWriteLog; _createdCharts: typeof createdCharts } = {
    Worksheets: {
      get Count() {
        return sheets.size;
      },
      Item: (indexOrName: number | string) => {
        if (typeof indexOrName === 'string') return sheets.get(indexOrName);
        return Array.from(sheets.values())[indexOrName - 1];
      },
      Add: () => makeSheet(`Sheet${sheets.size + 1}`)
    },
    Names: {
      Add: (name: string, refersTo: unknown) => {
        names.set(name, { Name: name, RefersTo: refersTo });
      }
    },
    _sheets: sheets,
    _names: names,
    _rangeWriteLog: rangeWriteLog,
    _createdCharts: createdCharts
  };

  // Rename hook when builder sets ws.Name = 'X'
  const origAdd = wb.Worksheets.Add;
  wb.Worksheets.Add = () => {
    const ws = origAdd();
    let currentName = ws.Name;
    Object.defineProperty(ws, 'Name', {
      get: () => currentName,
      set: (next: string) => {
        sheets.delete(currentName);
        currentName = next;
        sheets.set(currentName, ws);
      }
    });
    return ws;
  };

  return wb;
}

describe('WPS PoC Batch 2 builders (batched IPC & fallback probes)', () => {
  it('wpsAuxWriter writes 100-row Mekko matrix in a single batched Value2 assignment and shifts right by 2 cols when occupied', () => {
    const wb = createMockWpsWorkbook({
      prefillCells: [{ sheet: 'Sheet1', r: 2, c: 2, v: 'OCCUPIED' }]
    });
    const ws = wb.Worksheets.Add();
    ws.Name = 'Sheet1';

    const mekko = calculateMekko([
      { name: '华东', width: 45, height: 82 },
      { name: '华南', width: 35, height: 64 },
      { name: '华北', width: 20, height: 91 }
    ]);
    expect(mekko.success).toBe(true);
    const plan = mekko.value!;
    const matrix: unknown[][] = [
      ['', ...plan.categories.map((c) => c.name)],
      ...plan.matrixRows.map((row, idx) => [`${idx + 1}%`, ...row])
    ];

    const placement = allocateAndWriteWpsAux(ws, 1, 1, matrix, 'mekko', '静态快照', 'IC_TEST_MEKKO');

    // Preferred col 1 collides with (2,2), so it must shift right by cols + 2 = 4 + 2 = 6 -> col 7
    expect(placement.startCol).toBe(7);

    // Exactly ONE multi-row Value2 write for the 101-row matrix (0 cell-by-cell writes for data!)
    const dataWrites = wb._rangeWriteLog.filter((w) => w.kind === 'Value2' && w.rows === 101 && w.cols === 4);
    expect(dataWrites).toHaveLength(1);
    const cellWrites = wb._rangeWriteLog.filter((w) => w.rows === 1 && w.cols === 1);
    // Only 1 single-cell write allowed: the banner text
    expect(cellWrites).toHaveLength(1);
  });

  it('poc3PrimitivesBuilder falls back to referenceLine helper series and records degradedFlags when custom range-ref ErrorBar throws', () => {
    const wb = createMockWpsWorkbook({ throwOnCustomErrorBar: true });
    const summary = buildWpsPoc3DemoSheet(wb);

    expect(summary).toContain('PoC-3');
    const dumbChart = wb._createdCharts.find((c) => c.shapeAltText.includes('IC_POC3_DUMB'));
    expect(dumbChart).toBeDefined();
    expect(dumbChart!.shapeAltText).toContain('wpsStaticOrHelperErrorBar');
    expect(dumbChart!.shapeAltText).toContain('referenceLine');

    // Bar reverse must keep NextToAxis (4) and ReversePlotOrder = true
    const barChart = wb._createdCharts.find((c) => c.shapeAltText.includes('IC_POC3_BAR'));
    expect(barChart).toBeDefined();
    expect(barChart!.chart._axes.get('1:1').ReversePlotOrder).toBe(true);
    expect(barChart!.chart._axes.get('2:1').TickLabelPosition).toBe(4);
    expect(barChart!.chart._axes.get('2:1').TickLabels.NumberFormat).toBe('0.0,,"M"');
  });

  it('poc8DerivedBuilder places Waffle in _InkCraft_Data, registers _InkCraft_Range_IC_POC8_WAFFLE, and tags all charts with metadata', () => {
    const wb = createMockWpsWorkbook();
    const summary = buildWpsPoc8DemoSheets(wb);

    expect(summary).toContain('PoC-8');
    expect(wb._sheets.has('_InkCraft_Data')).toBe(true);
    expect(wb._names.has('_InkCraft_Range_IC_POC8_WAFFLE')).toBe(true);

    const dataSheet = wb._sheets.get('_InkCraft_Data');
    expect(dataSheet._formatConditionsLog).toHaveLength(1);
    expect(dataSheet._formatConditionsLog[0].formula1).toBe(13);

    // 8 chart objects on PoC8_高风险衍生图门禁 (Gauge, Bullet, Mekko, Rose, 4 Panel subplots)
    const poc8Charts = wb._createdCharts.filter((c) => c.sheet === 'PoC8_高风险衍生图门禁');
    expect(poc8Charts).toHaveLength(8);
    for (const c of poc8Charts) {
      expect(c.shapeAltText).toContain('<!--INKCRAFT:{');
    }
  });

  it('poc2StatsBuilder writes Histogram COUNTIFS in a batched Formula write and builds Boxplot cleanly', () => {
    const wb = createMockWpsWorkbook({ throwOnCustomErrorBar: true });
    const summary = buildWpsPoc2DemoSheet(wb);

    expect(summary).toContain('PoC-2');
    const formulaBatches = wb._rangeWriteLog.filter((w) => w.kind === 'Formula' && w.rows >= 2);
    expect(formulaBatches.length).toBeGreaterThanOrEqual(1);
    const poc2Charts = wb._createdCharts.filter((c) => c.sheet === 'PoC2_统计图验证');
    expect(poc2Charts).toHaveLength(2);
  });
});
