import { describe, expect, it } from 'vitest';
import {
  captureWpsChartState,
  restoreWpsChartState
} from '../../src/InkCraft.Wps/src/engine/wpsChartStatePreserver';
import {
  applyWpsOneClickPolish,
  auditWpsChart
} from '../../src/InkCraft.Wps/src/engine/wpsChartAudit';
import { buildWpsPoc3DemoSheet } from '../../src/InkCraft.Wps/src/poc2/poc3PrimitivesBuilder';

describe('Task 4: ChartStatePreserver, 6-rule ChartAudit & Live L2 Formulas (TS)', () => {
  it('captures and restores user Left/Top/Width/Height, custom title, and user AltText while updating metadata', () => {
    const chartObj: any = {
      Left: 123.5,
      Top: 88.25,
      Width: 540,
      Height: 310,
      ShapeRange: {
        AlternativeText: '财务部季度图\n<!--INKCRAFT:{"schemaVersion":1,"id":"IC_1"}-->'
      },
      Chart: {
        HasTitle: true,
        ChartTitle: { Text: '我的自定义复盘标题' }
      }
    };

    const captured = captureWpsChartState(chartObj);
    expect(captured.left).toBe(123.5);
    expect(captured.top).toBe(88.25);
    expect(captured.width).toBe(540);
    expect(captured.height).toBe(310);
    expect(captured.titleText).toBe('我的自定义复盘标题');
    expect(captured.userAltTextPrefix).toBe('财务部季度图');

    // Simulate rebuild resetting bounds & title
    chartObj.Left = 0;
    chartObj.Top = 0;
    chartObj.Width = 400;
    chartObj.Height = 250;
    chartObj.Chart.ChartTitle.Text = '默认标题';

    restoreWpsChartState(chartObj, captured);
    expect(chartObj.Left).toBe(123.5);
    expect(chartObj.Top).toBe(88.25);
    expect(chartObj.Width).toBe(540);
    expect(chartObj.Height).toBe(310);
    expect(chartObj.Chart.ChartTitle.Text).toBe('我的自定义复盘标题');
  });

  it('audits 6 publication rules on a raw native chart and resolves all findings via applyWpsOneClickPolish', () => {
    const makeAxis = () => ({
      MajorTickMark: 2,
      MinorTickMark: 2,
      HasMajorGridlines: true,
      TickLabels: { Font: { Name: 'Calibri', Size: 10, Color: 0 } },
      Format: { Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1.5 } },
      MajorGridlines: { Format: { Line: { Visible: 1, ForeColor: { RGB: 0x000000 }, Weight: 1.5, DashStyle: 1 } } }
    });
    const catAx = makeAxis();
    const valAx = makeAxis();
    const s1 = { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { ForeColor: { RGB: 0 } } } };

    const chartObj: any = {
      Chart: {
        HasTitle: true,
        HasLegend: true,
        Legend: {
          Position: -4152, // Right
          Format: { Line: { Visible: 1 }, Fill: { Visible: 1 }, TextFrame2: { TextRange: { Font: { Name: 'Calibri', Size: 10, Fill: { ForeColor: { RGB: 0 } } } } } }
        },
        ChartTitle: {
          Text: '原始销售图',
          Format: { TextFrame2: { TextRange: { Font: { Name: 'Calibri', NameFarEast: '宋体', Size: 12, Bold: 0, Fill: { ForeColor: { RGB: 0 } } } } } }
        },
        ChartArea: {
          Format: {
            Fill: { ForeColor: { RGB: 0 } },
            Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1.5 },
            TextFrame2: { TextRange: { Font: { Name: 'Calibri', NameFarEast: '宋体', Size: 10, Fill: { ForeColor: { RGB: 0 } } } } }
          }
        },
        PlotArea: { Format: { Fill: { Visible: 1 }, Line: { Visible: 1 } } },
        SeriesCollection: (i?: number) => (typeof i === 'number' ? s1 : { Count: 1 }),
        Axes: (type: number) => (type === 1 ? catAx : valAx)
      }
    };

    const before = auditWpsChart(chartObj.Chart);
    expect(before.items).toHaveLength(6);
    expect(before.passCount).toBeLessThan(6);

    applyWpsOneClickPolish(chartObj, 'ink_blue_orange');

    const after = auditWpsChart(chartObj.Chart);
    expect(after.passCount).toBe(6);
  });

  it('Dumbbell PoC-3 builder emits live Excel 2016 =MAX(0,...) formulas in batched 2D Formula write', () => {
    const formulaWrites: unknown[][][] = [];
    const sheets = new Map<string, any>();
    const makeSheet = (name: string) => {
      let curName = name;
      const ws: any = {
        get Name() { return curName; },
        set Name(n: string) { sheets.delete(curName); curName = n; sheets.set(curName, ws); },
        Cells: { Item: (r: number, c: number) => ({ _r: r, _c: c, Value2: null }), Clear: () => {} },
        Range: (a: any, b: any) => ({
          Address: `$R${a._r}C${a._c}:$R${b._r}C${b._c}`,
          MergeCells: false,
          HasFormula: false,
          Value2: null,
          set Formula(v: unknown[][]) { formulaWrites.push(v); },
          Interior: { Color: 0 },
          Font: { Size: 9, Color: 0 }
        }),
        ChartObjects: () => ({
          Count: 0,
          Add: () => {
            const series: any[] = [];
            const makeS = () => ({
              Name: '', XValues: null, Values: null, MarkerStyle: 0, HasDataLabels: false,
              Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } },
              ErrorBars: { EndStyle: 1, Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1 } } },
              ErrorBar: () => {},
              DataLabels: () => ({ ShowValue: false, ShowRange: false, Position: 0, Format: { TextFrame2: { TextRange: { InsertChartField: () => {}, Font: { Fill: { ForeColor: { RGB: 0 } } } } } } })
            });
            return {
              Chart: {
                ChartType: 0, HasTitle: false, HasLegend: false, ChartTitle: { Text: '' },
                SetSourceData: () => { series.push(makeS()); },
                SeriesCollection: (i?: number) => (typeof i === 'number' ? series[i - 1] : { Count: series.length, NewSeries: () => { const s = makeS(); series.push(s); return s; } }),
                ChartGroups: () => ({ GapWidth: 65 }),
                Axes: () => ({ ReversePlotOrder: false, TickLabelPosition: 4, MinimumScale: 0, MaximumScale: 100, TickLabels: { NumberFormat: '', Font: {} }, Format: { Line: { ForeColor: {} } }, MajorGridlines: { Format: { Line: { ForeColor: {} } } } })
              },
              ShapeRange: { AlternativeText: '' },
              Delete: () => {}
            };
          }
        })
      };
      sheets.set(curName, ws);
      return ws;
    };
    const wb: any = {
      Worksheets: { get Count() { return sheets.size; }, Item: (i: number) => Array.from(sheets.values())[i - 1], Add: () => makeSheet(`S${sheets.size + 1}`) },
      Names: { Add: () => {} }
    };

    buildWpsPoc3DemoSheet(wb);
    const allFormulas = formulaWrites.flat(2).map(String);
    expect(allFormulas.some((f) => f.startsWith('=MAX(0,'))).toBe(true);
  });
});
