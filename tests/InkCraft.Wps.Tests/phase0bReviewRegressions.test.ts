import { describe, expect, it } from 'vitest';
import { calculateHistogram } from '../../src/InkCraft.Wps/src/charts/histogram';
import { calculateBoxplot } from '../../src/InkCraft.Wps/src/charts/boxplot';
import { calculatePanelLayout } from '../../src/InkCraft.Wps/src/charts/panel';
import {
  allocateAndWriteWpsAux,
  appendOrReplaceMetadataEnvelope,
  buildSheetRangeRef,
  escapeSheetName
} from '../../src/InkCraft.Wps/src/poc2/wpsAuxWriter';
import { buildWpsPoc3DemoSheet } from '../../src/InkCraft.Wps/src/poc2/poc3PrimitivesBuilder';
import { buildWpsPoc8DemoSheets } from '../../src/InkCraft.Wps/src/poc2/poc8DerivedBuilder';

describe('Phase 0B whole-branch review regressions (TS)', () => {
  it('Histogram rejects tiny binWidth overflow, validates options on constant data, and preserves small-scale labels', () => {
    const overflow = calculateHistogram([0, 10, 20, 30, 100], { mode: 'binWidth', binWidth: 1e-15 });
    expect(overflow.success).toBe(false);
    expect(overflow.errorCode).toBe('IC-E002');

    const badOnConst = calculateHistogram([5, 5, 5, 5], { mode: 'binWidth', binWidth: -1 });
    expect(badOnConst.success).toBe(false);
    expect(badOnConst.errorCode).toBe('IC-E002');

    const small = calculateHistogram([0.001, 0.002, 0.003, 0.004, 0.005], { mode: 'binCount', binCount: 4 });
    expect(small.success).toBe(true);
    expect(new Set(small.value!.bins.map((b) => b.label)).size).toBe(4);
  });

  it('Boxplot omits outlier SeriesRole when no outliers exist and warns on negative Q1', () => {
    const clean = calculateBoxplot([{ name: 'Clean', values: [10, 12, 14, 16, 18] }]);
    expect(clean.success).toBe(true);
    expect(clean.seriesRoles).toHaveLength(4);
    expect(clean.seriesRoles.some((r) => r.role === 'outlier')).toBe(false);

    const neg = calculateBoxplot([{ name: 'Neg', values: [-20, -10, -5, 0, 5] }]);
    expect(neg.success).toBe(true);
    expect(neg.warnings.some((w) => w.code === 'IC-W001')).toBe(true);
  });

  it('Panel pads degenerate constant Y bounds with IC-W001', () => {
    const res = calculatePanelLayout(
      [1, 2, 3],
      [
        { name: 'A', values: [10, 10, 10] },
        { name: 'B', values: [10, 10, 10] }
      ]
    );
    expect(res.success).toBe(true);
    expect(res.value!.yMin).toBeLessThan(res.value!.yMax);
    expect(res.warnings.some((w) => w.code === 'IC-W001')).toBe(true);
  });

  it('wpsAuxWriter uses cross-host <!--INKCRAFT:{...}--> envelope and exact SheetNameEscaper quoting', () => {
    const alt = appendOrReplaceMetadataEnvelope('User Alt', {
      schemaVersion: 1,
      id: 'IC_TEST',
      objectModel: 'Chart',
      chartType: 'histogram',
      sourceSheet: { name: 'A1' },
      sourceRange: 'A1:A10',
      auxMode: 'sameSheetRight',
      auxSheet: { name: 'A1' },
      auxRange: '$D$1:$E$5',
      refreshMode: 'liveFormula',
      seriesRoles: [{ index: 1, role: 'primary' }],
      degradedFlags: [],
      memberIds: [],
      params: {}
    });
    expect(alt).toContain('<!--INKCRAFT:{');
    expect(alt).not.toContain('InkCraftMeta:v1');

    // Must unconditionally quote cell-ref / boolean sheet names identically to C# SheetNameEscaper
    expect(escapeSheetName('A1')).toBe("'A1'");
    expect(escapeSheetName('R1C1')).toBe("'R1C1'");
    expect(escapeSheetName('TRUE')).toBe("'TRUE'");
    expect(buildSheetRangeRef("Q1'26", ' $A$2:$A$10 ')).toBe("'Q1''26'!$A$2:$A$10");
    expect(() => escapeSheetName('   ')).toThrow();
  });

  it('wpsAuxWriter rejects blocks with HasFormula=true (empty string result) and ListObjects overlap', () => {
    const makeCell = (r: number, c: number) => ({ _r: r, _c: c, Value2: null });
    const ws: any = {
      Name: 'UserSheet',
      ListObjects: {
        Count: 1,
        Item: () => ({ Range: { Row: 1, Column: 6, Rows: { Count: 5 }, Columns: { Count: 2 } } })
      },
      Cells: { Item: (r: number, c: number) => makeCell(r, c) },
      Range: (a: any, b: any) => ({
        Address: `$R${a._r}C${a._c}:$R${b._r}C${b._c}`,
        MergeCells: false,
        // Formula returning "" sits at col 1..3
        HasFormula: a._c <= 3 ? true : false,
        Value2: null,
        Interior: { Color: 0 },
        Font: { Size: 9, Color: 0 }
      })
    };

    const placed = allocateAndWriteWpsAux(ws, 1, 1, [['H1', 'H2'], [1, 2]], 'test', '静态快照', 'IC_COLLISION');
    // Col 1 collides with HasFormula; shift +4 -> Col 5 collides with ListObject at col 6 (1-cell border!); shift +4 -> Col 9
    expect(placed.startCol).toBe(9);
  });

  it('WPS Dumbbell avoids HasErrorBars=true pre-toggle, uses sheet-qualified InsertChartField, and Bullet passes xlErrorBarTypeFixedValue (1)', () => {
    const errorBarCalls: Array<{ chartTitle: string; dir: number; inc: number; type: number; hasErrorBarsBefore: boolean }> = [];
    const insertFieldArgs: string[] = [];
    const sheets = new Map<string, any>();

    function makeSheet(name: string) {
      let curName = name;
      const ws: any = {
        get Name() { return curName; },
        set Name(n: string) { sheets.delete(curName); curName = n; sheets.set(curName, ws); },
        Cells: {
          Item: (r: number, c: number) => ({ _r: r, _c: c, Value2: null }),
          Clear: () => {}
        },
        Range: (a: any, b: any) => ({
          Address: `$R${a._r}C${a._c}:$R${b._r}C${b._c}`,
          MergeCells: false,
          HasFormula: false,
          Value2: null,
          Interior: { Color: 0 },
          Font: { Size: 9, Color: 0 },
          Borders: { Color: 0, Weight: 2 },
          FormatConditions: { Delete: () => {}, Add: () => ({ Interior: { Color: 0 } }) }
        }),
        ChartObjects: () => ({
          Count: 0,
          Add: () => {
            const seriesList: any[] = [];
            const ch: any = {
              ChartType: 0,
              HasTitle: false,
              HasLegend: false,
              ChartTitle: { Text: '' },
              SetSourceData: () => {
                for (let i = 0; i < 5; i++) seriesList.push(makeSeries(ch));
              },
              SeriesCollection: (i?: number) => {
                if (typeof i === 'number') {
                  while (seriesList.length < i) seriesList.push(makeSeries(ch));
                  return seriesList[i - 1];
                }
                return {
                  Count: seriesList.length,
                  NewSeries: () => {
                    const s = makeSeries(ch);
                    seriesList.push(s);
                    return s;
                  }
                };
              },
              ChartGroups: () => ({ GapWidth: 0, Overlap: 0, FirstSliceAngle: 0, DoughnutHoleSize: 50 }),
              Axes: () => ({ ReversePlotOrder: false, TickLabelPosition: 4, MinimumScale: 0, MaximumScale: 100, TickLabels: { NumberFormat: '' } })
            };
            return { Chart: ch, ShapeRange: { AlternativeText: '' }, Delete: () => {} };
          }
        })
      };
      sheets.set(curName, ws);
      return ws;
    }

    function makeSeries(ch: any) {
      let hasErr = false;
      return {
        Name: '',
        ChartType: 0,
        AxisGroup: 1,
        XValues: null,
        Values: null,
        MarkerStyle: 0,
        HasDataLabels: false,
        get HasErrorBars() { return hasErr; },
        set HasErrorBars(v: boolean) { hasErr = v; },
        Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } },
        ErrorBars: { EndStyle: 1, Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1 } } },
        Points: () => ({ Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 } } } }),
        DataLabels: () => ({
          ShowValue: false,
          ShowRange: false,
          Format: { TextFrame2: { TextRange: { InsertChartField: (_f: number, addr: string) => insertFieldArgs.push(addr) } } }
        }),
        ErrorBar: (dir: number, inc: number, type: number) => {
          errorBarCalls.push({ chartTitle: ch.ChartTitle.Text, dir, inc, type, hasErrorBarsBefore: hasErr });
        }
      };
    }

    const wb: any = {
      Worksheets: {
        get Count() { return sheets.size; },
        Item: (idx: number) => Array.from(sheets.values())[idx - 1],
        Add: () => makeSheet(`Sheet${sheets.size + 1}`)
      },
      Names: { Add: () => {} }
    };

    buildWpsPoc3DemoSheet(wb);
    buildWpsPoc8DemoSheets(wb);

    const dumbErr = errorBarCalls.find((e) => e.chartTitle.includes('哑铃图'));
    expect(dumbErr).toBeDefined();
    expect(dumbErr!.hasErrorBarsBefore).toBe(false);
    expect(insertFieldArgs[0]).toContain('!');

    const bulletErr = errorBarCalls.find((e) => e.chartTitle.includes('子弹图'));
    expect(bulletErr).toBeDefined();
    expect(bulletErr!.dir).toBe(1); // xlY
    expect(bulletErr!.type).toBe(1); // xlErrorBarTypeFixedValue
  });
});
