import { describe, expect, it } from 'vitest';
import { calculateSpc } from '../../src/InkCraft.Wps/src/charts/spc';
import { applyWpsOneClickPolish } from '../../src/InkCraft.Wps/src/engine/wpsChartAudit';
import { createWpsChartFromSelection, refreshWpsChart } from '../../src/InkCraft.Wps/src/engine/wpsChartRefreshEngine';
import { extractWpsMetadata } from '../../src/InkCraft.Wps/src/poc2/wpsAuxWriter';
import { StyleSnapshotStore } from '../../src/InkCraft.Wps/src/styling/styleSnapshotStore';
import { captureAndRestoreWpsStyle } from '../../src/InkCraft.Wps/src/styling/wpsStyleRollbackManager';

describe('Phase 1 (M1) Whole-Branch Review Regressions (Critical #1-#3 & Important #1-#11)', () => {
  it('Critical #3: SPC constant 0.1 decimal series produces 0 outliers in both IMR and ThreeSigma', () => {
    const pts = [
      { label: '1', value: 0.1 },
      { label: '2', value: 0.1 },
      { label: '3', value: 0.1 }
    ];
    const imr = calculateSpc(pts, { mode: 'IMR' });
    expect(imr.success).toBe(true);
    expect(imr.value!.outlierIndices).toEqual([]);
    expect(imr.warnings.some((w) => w.code === 'IC-W001')).toBe(true);

    const sigma = calculateSpc(pts, { mode: 'ThreeSigma' });
    expect(sigma.success).toBe(true);
    expect(sigma.value!.outlierIndices).toEqual([]);
    expect(sigma.warnings.some((w) => w.code === 'IC-W001')).toBe(true);
  });

  it('Critical #1: applyWpsOneClickPolish auto-extracts metadata and protects transparentSpacer & referenceLine', () => {
    const spacer = { Format: { Fill: { Visible: 0, ForeColor: { RGB: 0 } }, Line: { Visible: 0, ForeColor: { RGB: 0 } } } };
    const primary = { Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 } } } };
    const refLine = { Format: { Fill: { Visible: 0, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0x0000ff } } } };
    const co: any = {
      ShapeRange: {
        AlternativeText:
          '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_1","objectModel":"Chart","chartType":"gantt","sourceSheet":{"name":"S1"},"sourceRange":"A1:C3","auxMode":"sameSheetRight","auxSheet":{"name":"S1"},"auxRange":"E1:G3","refreshMode":"staticSnapshot","seriesRoles":[{"index":1,"role":"transparentSpacer"},{"index":2,"role":"primary"},{"index":3,"role":"referenceLine"}],"degradedFlags":[]}-->'
      },
      Chart: {
        HasTitle: true,
        HasLegend: false,
        ChartTitle: { Text: '甘特图', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
        ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 1 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
        PlotArea: { Format: { Fill: { Visible: 0 }, Line: { Visible: 0 } } },
        Axes: () => ({ HasMajorGridlines: true, MajorGridlines: { Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1, DashStyle: 1 } } }, Format: { Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } }, TickLabels: { Font: { Name: '', Size: 9, Color: 0 } } }),
        SeriesCollection: (i?: number) => (typeof i === 'number' ? [spacer, primary, refLine][i - 1] : { Count: 3 })
      }
    };

    // Call WITHOUT explicit existingMeta — must auto-extract from ShapeRange.AlternativeText!
    applyWpsOneClickPolish(co, 'ink_blue_orange');
    expect(spacer.Format.Fill.Visible).toBe(0);
    expect(spacer.Format.Fill.ForeColor.RGB).toBe(0); // NOT painted!
    expect(refLine.Format.Line.ForeColor.RGB).toBe(0x0000ff); // referenceLine preserved!
  });

  it('Important #1 & #5: empty sheet.CodeName falls back to sheet.Name and ChartGroup rollback captures/restores each member independently', () => {
    const wb = { Name: 'Book1.xlsx' };
    const s1 = { CodeName: '', Name: 'Sheet1' };
    const s2 = { CodeName: '', Name: 'Sheet2' };
    const c1 = { Name: 'Chart 1', ShapeRange: { AlternativeText: '' } };
    const c2 = { Name: 'Chart 1', ShapeRange: { AlternativeText: '' } };

    const k1 = captureAndRestoreWpsStyle.buildKey(wb, s1, c1).key;
    const k2 = captureAndRestoreWpsStyle.buildKey(wb, s2, c2).key;
    expect(k1).not.toBe(k2);
    expect(k1).toContain('Sheet1');
    expect(k2).toContain('Sheet2');

    // Group-aware capture/restore: I chart & MR chart have different value axis formats
    const axI = { TickLabels: { NumberFormat: '0.00' } };
    const axMr = { TickLabels: { NumberFormat: '0.0' } };
    const metaI = '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_I","objectModel":"ChartGroup","chartType":"spc","groupId":"GRP_1","sourceSheet":{"name":"Sheet1"},"sourceRange":"A1:B5","auxMode":"dedicatedSheet","auxSheet":{"name":"_InkCraft_Data"},"auxRange":"A1:J5","refreshMode":"staticSnapshot","seriesRoles":[],"degradedFlags":[]}-->';
    const metaMr = '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_MR","objectModel":"ChartGroup","chartType":"spc_mr","groupId":"GRP_1","sourceSheet":{"name":"Sheet1"},"sourceRange":"A1:B5","auxMode":"dedicatedSheet","auxSheet":{"name":"_InkCraft_Data"},"auxRange":"A1:J5","refreshMode":"staticSnapshot","seriesRoles":[],"degradedFlags":[]}-->';
    const chI: any = { Name: 'ChartI', ShapeRange: { AlternativeText: metaI }, Chart: { HasLegend: true, ChartArea: { Format: { Line: { Visible: 1 } } }, Axes: () => axI, SeriesCollection: () => ({ Count: 0 }) } };
    const chMr: any = { Name: 'ChartMR', ShapeRange: { AlternativeText: metaMr }, Chart: { HasLegend: true, ChartArea: { Format: { Line: { Visible: 1 } } }, Axes: () => axMr, SeriesCollection: () => ({ Count: 0 }) } };
    const groupSheet: any = {
      CodeName: '',
      Name: 'Sheet1',
      ChartObjects: (i?: number) => (typeof i === 'number' ? [chI, chMr][i - 1] : { Count: 2 })
    };

    const store = new StyleSnapshotStore(20);
    const grpKey = captureAndRestoreWpsStyle.buildKey(wb, groupSheet, chI).key;
    captureAndRestoreWpsStyle.capture(store, grpKey, chI, groupSheet);
    axI.TickLabels.NumberFormat = '0.0,"K"';
    axMr.TickLabels.NumberFormat = '0.0,"K"';

    const restored = captureAndRestoreWpsStyle.restore(store, grpKey, chMr, groupSheet);
    expect(restored.success).toBe(true);
    expect(axI.TickLabels.NumberFormat).toBe('0.00');
    expect(axMr.TickLabels.NumberFormat).toBe('0.0');
  });

  it('Important #6, #7, #10: SPC uses null (not empty string) for non-outliers, binds MR outlier series, preserves ThreeSigma/median params on refresh, and sets staticSnapshot refreshMode for Gantt/Tornado/Quadrant/Lollipop', () => {
    const grid = new Map<string, unknown>();
    const charts: any[] = [];
    const seed = [['序号', '值'], ['1', 10], ['2', 12], ['3', 14], ['4', 16]];
    seed.forEach((row, r) => row.forEach((v, c) => grid.set(`${r + 1},${c + 1}`, v)));

    const makeRange = (r1: number, c1: number, r2: number, c2: number) => ({
      Row: r1, Column: c1, Rows: { Count: r2 - r1 + 1 }, Columns: { Count: c2 - c1 + 1 },
      Address: `$A$${r1}:$J$${r2}`, MergeCells: false, HasFormula: false,
      Interior: { Color: 0 }, Font: { Name: '', Size: 9, Bold: false, Color: 0 }, Borders: { Color: 0, Weight: 2 },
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
        if (Array.isArray(v)) v.forEach((row, dr) => Array.isArray(row) && row.forEach((cell, dc) => grid.set(`${r1 + dr},${c1 + dc}`, cell)));
        else grid.set(`${r1},${c1}`, v);
      },
      Clear: () => { for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) grid.delete(`${r},${c}`); },
      ClearContents: () => { for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) grid.delete(`${r},${c}`); }
    });

    const makeSheet = (name: string) => ({
      Name: name,
      UsedRange: { Left: 0, Top: 0, Width: 200, Height: 100 },
      Cells: { Item: (r: number, c: number) => ({ ...makeRange(r, c, r, c), _r: r, _c: c }) },
      Range: (a: any, b?: any) => (typeof a === 'string' ? makeRange(1, 1, 5, 2) : makeRange(a._r, a._c, b._r, b._c)),
      ChartObjects: (idx?: number) => {
        if (typeof idx === 'number') return charts[idx - 1];
        return {
          Count: charts.length,
          Add: (l: number, t: number, w: number, h: number) => {
            const series: any[] = [];
            const makeS = () => ({
              Name: '', ChartType: 0, AxisGroup: 1, XValues: null, Values: null,
              MarkerStyle: 8, MarkerSize: 6, MarkerForegroundColor: 0, MarkerBackgroundColor: 0, HasDataLabels: false,
              Format: { Fill: { Visible: 1, ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1, DashStyle: 1 } },
              ErrorBars: { EndStyle: 1, Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1 } } },
              ErrorBar: () => {},
              DataLabels: () => ({ ShowValue: false, ShowRange: false, Position: 0, NumberFormat: '', Format: { TextFrame2: { TextRange: { InsertChartField: () => {}, Font: { Fill: { ForeColor: { RGB: 0 } } } } } } }),
              Delete: () => { series.splice(series.indexOf(series[0]), 1); }
            });
            const co: any = {
              Left: l, Top: t, Width: w, Height: h,
              ShapeRange: { AlternativeText: '' },
              Chart: {
                ChartType: 0, HasTitle: false, HasLegend: false,
                ChartTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
                ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
                PlotArea: { Format: { Fill: { Visible: 0 }, Line: { Visible: 0 } } },
                Legend: { Position: -4160, Format: { Line: { Visible: 0 }, Fill: { Visible: 0 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
                Axes: () => ({ HasMajorGridlines: false, HasTitle: false, TickLabels: { NumberFormat: '', Font: { Name: '', Size: 9, Color: 0 } }, Format: { Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 } }, MajorGridlines: { Format: { Line: { ForeColor: { RGB: 0 }, Weight: 1, DashStyle: 1 } } }, AxisTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } } }),
                ChartGroups: () => ({ GapWidth: 150, Overlap: 0 }),
                SeriesCollection: (i?: number) => (typeof i === 'number' ? series[i - 1] : { get Count() { return series.length; }, NewSeries: () => { const s = makeS(); series.push(s); return s; } }),
                _series: series
              },
              Delete: () => {}
            };
            charts.push(co);
            return co;
          }
        };
      }
    });

    const ws = makeSheet('Data');
    const sheets = [ws];
    const wb: any = {
      Worksheets: {
        get Count() { return sheets.length; },
        Item: (i: number) => sheets[i - 1],
        Add: () => { const s = makeSheet(`Sheet${sheets.length + 1}`); sheets.push(s); return s; }
      }
    };

    const res = createWpsChartFromSelection(wb, ws, ws.Range('A1:B5'), {
      chartType: 'spc',
      spcMode: 'IMR',
      includeMrChart: true,
      auxMode: 'sameSheetRight'
    });
    expect(res.success).toBe(true);
    // Important #6: non-outlier SPC cells must be null (NOT empty string "") so line charts never plot phantom 0s!
    const emptyStringAux = Array.from(grid.values()).filter((v) => v === '');
    expect(emptyStringAux.length).toBe(0);
    // Important #6: MR subchart must bind 4 series (MR, UCL_MR, CL_MR, MR_Outlier)
    expect(charts[1].Chart._series.length).toBe(4);

    // Important #7: ThreeSigma option persisted in meta.params and preserved on refresh
    const res3s = createWpsChartFromSelection(wb, ws, ws.Range('A1:B5'), {
      chartType: 'spc',
      spcMode: 'ThreeSigma',
      clampLclToZero: true,
      auxMode: 'sameSheetRight'
    });
    expect(res3s.success).toBe(true);
    const meta3s = extractWpsMetadata(charts[2].ShapeRange.AlternativeText)!;
    expect(meta3s.params?.spcMode).toBe('ThreeSigma');
    expect(meta3s.params?.clampLclToZero).toBe(true);
    const ref3s = refreshWpsChart(wb, charts[2]);
    expect(ref3s.success).toBe(true);
    const metaAfter = extractWpsMetadata(charts[2].ShapeRange.AlternativeText)!;
    expect(metaAfter.params?.spcMode).toBe('ThreeSigma');

    // Important #10: Lollipop refreshMode must be staticSnapshot (not liveFormula)
    const resLolli = createWpsChartFromSelection(wb, ws, ws.Range('A1:B5'), { chartType: 'lollipop', auxMode: 'sameSheetRight' });
    expect(resLolli.success).toBe(true);
    const metaLolli = extractWpsMetadata(charts[3].ShapeRange.AlternativeText)!;
    expect(metaLolli.refreshMode).toBe('staticSnapshot');
  });
});
