import { describe, expect, it } from 'vitest';
import {
  applyWpsNaBreakMirror,
  bindWpsTable,
  createWpsControlLinkedChart,
  createWpsDynamicNames
} from '../../src/InkCraft.Wps/src/dynamic/wpsDynamicInteractionService';
import {
  clearWpsRangeVisual,
  deleteWpsManagedObjectOrGroup
} from '../../src/InkCraft.Wps/src/engine/wpsChartRefreshEngine';

function createDynamicMockWb(seed: unknown[][]) {
  const sheets = new Map<string, any>();
  const wbNames = new Map<string, any>();

  function parseA1(addr: string) {
    const clean = addr.replace(/\$/g, '');
    const m = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i.exec(clean);
    if (!m) return { r1: 1, c1: 1, r2: 1, c2: 1 };
    const colToNum = (s: string) => s.toUpperCase().split('').reduce((a, ch) => a * 26 + (ch.charCodeAt(0) - 64), 0);
    const c1 = colToNum(m[1]);
    const r1 = Number(m[2]);
    const c2 = m[3] ? colToNum(m[3]) : c1;
    const r2 = m[4] ? Number(m[4]) : r1;
    return { r1, c1, r2, c2 };
  }

  function makeSheet(name: string, init?: unknown[][]) {
    const grid = new Map<string, unknown>();
    const formulas = new Map<string, string>();
    const validations: any[] = [];
    const listObjects: any[] = [];
    const chartObjects: any[] = [];
    const sheetNames = new Map<string, any>();

    if (init) {
      init.forEach((row, ri) => row.forEach((v, ci) => grid.set(`${ri + 1},${ci + 1}`, v)));
    }

    const colLetter = (c: number) => {
      let n = c, s = '';
      while (n > 0) { const rem = (n - 1) % 26; s = String.fromCharCode(65 + rem) + s; n = Math.floor((n - 1) / 26); }
      return s;
    };

    const makeRange = (r1: number, c1: number, r2: number, c2: number) => {
      const rng: any = {
        Row: r1, Column: c1,
        Rows: { Count: r2 - r1 + 1 },
        Columns: { Count: c2 - c1 + 1 },
        Address: `$${colLetter(c1)}$${r1}:$${colLetter(c2)}$${r2}`,
        MergeCells: false,
        HasFormula: false,
        Interior: { Color: 0 },
        Font: { Name: '', Size: 10, Bold: false, Color: 0 },
        FormatConditions: { Delete: () => {} },
        Validation: {
          Delete: () => {},
          Add: (...args: any[]) => validations.push({ addr: rng.Address, args })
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
        set Value2(val: unknown) {
          if (Array.isArray(val)) {
            (val as unknown[][]).forEach((row, ri) =>
              row.forEach((v, ci) => grid.set(`${r1 + ri},${c1 + ci}`, v))
            );
          } else {
            grid.set(`${r1},${c1}`, val);
          }
        },
        set Formula(val: unknown) {
          if (Array.isArray(val)) {
            (val as string[][]).forEach((row, ri) =>
              row.forEach((v, ci) => formulas.set(`${r1 + ri},${c1 + ci}`, String(v)))
            );
          } else {
            formulas.set(`${r1},${c1}`, String(val));
          }
        },
        Clear: () => {
          for (let r = r1; r <= r2; r++) {
            for (let c = c1; c <= c2; c++) {
              grid.delete(`${r},${c}`);
              formulas.delete(`${r},${c}`);
            }
          }
        },
        ClearContents: () => {
          for (let r = r1; r <= r2; r++) {
            for (let c = c1; c <= c2; c++) grid.delete(`${r},${c}`);
          }
        },
        ClearFormats: () => {}
      };
      return rng;
    };

    const ws: any = {
      Name: name,
      ProtectContents: false,
      _grid: grid,
      _formulas: formulas,
      _validations: validations,
      _listObjects: listObjects,
      _charts: chartObjects,
      _names: sheetNames,
      Cells: { Item: (r: number, c: number) => makeRange(r, c, r, c) },
      Range: (a: any, b?: any) => {
        if (typeof a === 'string') {
          const p = parseA1(a);
          return makeRange(p.r1, p.c1, p.r2, p.c2);
        }
        return makeRange(a.Row, a.Column, b ? b.Row : a.Row, b ? b.Column : a.Column);
      },
      get UsedRange() {
        let maxR = 1, maxC = 1;
        for (const k of grid.keys()) {
          const [r, c] = k.split(',').map(Number);
          if (r > maxR) maxR = r;
          if (c > maxC) maxC = c;
        }
        return Object.assign(makeRange(1, 1, maxR, maxC), { Left: 0, Top: 0, Width: maxC * 60, Height: maxR * 20 });
      },
      ListObjects: {
        get Count() { return listObjects.length; },
        Item: (i: number) => listObjects[i - 1],
        Add: (_srcType: number, sourceRange: any) => {
          const lo = { Name: `Table${listObjects.length + 1}`, Range: sourceRange };
          listObjects.push(lo);
          return lo;
        }
      },
      Names: {
        get Count() { return sheetNames.size; },
        Add: (n: string, refersTo: string) => {
          const entry = { Name: n, RefersTo: refersTo, Delete: () => sheetNames.delete(n) };
          sheetNames.set(n, entry);
          return entry;
        }
      },
      ChartObjects: (idx?: number) => {
        if (typeof idx === 'number') return chartObjects[idx - 1];
        return {
          get Count() { return chartObjects.length; },
          Add: (left: number, top: number, width: number, height: number) => {
            const seriesList: any[] = [];
            const co: any = {
              Name: `Chart_${chartObjects.length + 1}`,
              Left: left, Top: top, Width: width, Height: height,
              ShapeRange: { AlternativeText: '' },
              Chart: {
                ChartType: 4,
                DisplayBlanksAs: 3,
                HasTitle: false, HasLegend: false,
                ChartTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
                ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
                PlotArea: { Format: { Fill: { Visible: 0 }, Line: { Visible: 0 } } },
                Axes: () => ({ MajorTickMark: 0, MinorTickMark: 0, HasMajorGridlines: false, MajorGridlines: { Format: { Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1, DashStyle: 1 } } }, TickLabels: { Font: {} }, Format: { Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } } }),
                SetSourceData: () => { seriesList.push({ Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { ForeColor: { RGB: 0 }, Weight: 1 } }, DataLabels: () => ({ Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } }) }); },
                SeriesCollection: (i?: number) => {
                  if (typeof i === 'number') return seriesList[i - 1];
                  return { get Count() { return seriesList.length; }, NewSeries: () => { const s: any = { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { ForeColor: { RGB: 0 }, Weight: 1 } } }; seriesList.push(s); return s; } };
                },
                _series: seriesList
              },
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

  const ws = makeSheet('销售数据', seed);
  const wb: any = {
    _names: wbNames,
    Names: {
      get Count() { return wbNames.size; },
      Item: (i: number) => Array.from(wbNames.values())[i - 1],
      Add: (n: string, refersTo: string) => {
        const entry = { Name: n, RefersTo: refersTo, RefersToRange: ws.Range('A1:J10'), Delete: () => wbNames.delete(n) };
        wbNames.set(n, entry);
        return entry;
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

describe('M3 Dynamic Interaction Services & Safe Group/Range Cleanup', () => {
  it('binds range to ListObject, reuses existing table, and blocks merged/protected sheets', () => {
    const { wb, ws } = createDynamicMockWb([
      ['月份', '营收', '毛利'],
      ['1月', 120, 48],
      ['2月', 145, 56]
    ]);
    const res1 = bindWpsTable(wb, ws, ws.Range('A1:C3'));
    expect(res1.success, res1.message).toBe(true);
    expect(ws._listObjects.length).toBe(1);

    // Calling again on the same range reuses existing ListObject instead of duplicating
    const res2 = bindWpsTable(wb, ws, ws.Range('A1:C3'));
    expect(res2.success, res2.message).toBe(true);
    expect(ws._listObjects.length).toBe(1);
    expect(res2.message).toContain('复用');

    // Merged cells rejected with IC-E003
    const mergedRng = ws.Range('A1:C3');
    mergedRng.MergeCells = true;
    const resMerged = bindWpsTable(wb, ws, mergedRng);
    expect(resMerged.success).toBe(false);
    expect(resMerged.errorCode).toBe('IC-E003');

    // Protected sheet rejected with IC-E004
    ws.ProtectContents = true;
    const resProt = bindWpsTable(wb, ws, ws.Range('A1:C3'));
    expect(resProt.success).toBe(false);
    expect(resProt.errorCode).toBe('IC-E004');
  });

  it('creates non-volatile INDEX+MATCH dynamic names for each column', () => {
    const { wb, ws } = createDynamicMockWb([
      ['月份', '营收'],
      ['1月', 120],
      ['2月', 145]
    ]);
    const res = createWpsDynamicNames(wb, ws, ws.Range('A1:B3'));
    expect(res.success, res.message).toBe(true);
    expect(ws._names.size).toBe(2);
    const formulas = Array.from(ws._names.values()).map((e: any) => e.RefersTo);
    expect(formulas.some((f: string) => f.includes('MATCH(REPT("z",255)'))).toBe(true);
    expect(formulas.some((f: string) => f.includes('MATCH(9E+307'))).toBe(true);
  });

  it('creates control-linked dropdown + INDEX+MATCH live formula chart', () => {
    const { wb, ws } = createDynamicMockWb([
      ['月份', '营收', '毛利', '净利'],
      ['1月', 120, 48, 22],
      ['2月', 145, 56, 28]
    ]);
    const res = createWpsControlLinkedChart(wb, ws, ws.Range('A1:D3'), 'fluent_modern', 'standard_report', 'sameSheetRight');
    expect(res.success, res.message).toBe(true);
    expect(ws._validations.length).toBe(1);
    expect(ws._charts.length).toBe(1);
    const allFormulas = Array.from(ws._formulas.values()) as string[];
    expect(allFormulas.some((f) => f.includes('INDEX(') && f.includes('MATCH('))).toBe(true);
  });

  it('applies non-destructive NaBreak mirror for 2D line chart, rejects column chart with IC-E006, and warns on Excel 2016', () => {
    const { wb, ws } = createDynamicMockWb([
      ['月份', '营收'],
      ['1月', 120],
      ['2月', null],
      ['3月', 150]
    ]);
    const colChart = ws.ChartObjects().Add(300, 20, 400, 260);
    colChart.Chart.ChartType = 51; // xlColumnClustered -> rejected
    const bad = applyWpsNaBreakMirror(wb, ws, ws.Range('A1:B4'), colChart, false);
    expect(bad.success).toBe(false);
    expect(bad.errorCode).toBe('IC-E006');

    const lineChart = ws.ChartObjects().Add(300, 300, 400, 260);
    lineChart.Chart.ChartType = 4; // xlLine -> eligible
    const ok = applyWpsNaBreakMirror(wb, ws, ws.Range('A1:B4'), lineChart, false, 16, 4266);
    expect(ok.success, ok.message).toBe(true);
    expect(lineChart.Chart.DisplayBlanksAs).toBe(1);
    expect(ok.warnings?.some((w) => w.includes('IC-W001'))).toBe(true);
    const mirrorFormulas = Array.from(ws._formulas.values()) as string[];
    expect(mirrorFormulas.some((f) => f.includes('IF(ISERROR(') && f.includes('NA()'))).toBe(true);
  });

  it('safely deletes entire ChartGroup (leaving unrelated charts intact) and clears Waffle RangeVisual', () => {
    const { wb, ws } = createDynamicMockWb([['A', 1]]);
    const unrelated = ws.ChartObjects().Add(10, 10, 200, 150);
    unrelated.ShapeRange.AlternativeText = 'User chart';

    const grp1 = ws.ChartObjects().Add(220, 10, 200, 150);
    const grp2 = ws.ChartObjects().Add(430, 10, 200, 150);
    const meta1 = '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_P1","objectModel":"ChartGroup","chartType":"panel","groupId":"GRP_99","auxSheet":{"name":"销售数据"},"auxRange":"$F$1:$H$5"}-->';
    const meta2 = '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_P2","objectModel":"ChartGroup","chartType":"panel","groupId":"GRP_99","auxSheet":{"name":"销售数据"},"auxRange":"$F$1:$H$5"}-->';
    grp1.ShapeRange.AlternativeText = meta1;
    grp2.ShapeRange.AlternativeText = meta2;

    const delRes = deleteWpsManagedObjectOrGroup(wb, ws, grp1);
    expect(delRes.success, delRes.message).toBe(true);
    expect(ws._charts.length).toBe(1);
    expect(ws._charts[0]).toBe(unrelated);

    // RangeVisual clear deletes _InkCraft_Range_<id> name
    wb.Names.Add('_InkCraft_Range_WAFFLE1', "='销售数据'!$A$1:$J$10");
    expect(wb._names.size).toBe(1);
    const clearRes = clearWpsRangeVisual(wb, '_InkCraft_Range_WAFFLE1');
    expect(clearRes.success, clearRes.message).toBe(true);
    expect(wb._names.size).toBe(0);
  });
});
