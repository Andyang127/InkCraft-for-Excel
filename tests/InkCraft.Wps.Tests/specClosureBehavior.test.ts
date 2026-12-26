import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { applyWpsDirectLabels, auditWpsChart } from '../../src/InkCraft.Wps/src/engine/wpsChartAudit';
import { createWpsChartFromSelection } from '../../src/InkCraft.Wps/src/engine/wpsChartRefreshEngine';
import { applyWpsUnitScaleToGroup, createWpsWanScaledChartCopy } from '../../src/InkCraft.Wps/src/styling/wpsUnitScaleService';

const REPO_ROOT = path.resolve(__dirname, '..', '..');

describe('100% Spec Closure Behaviors (IC-E007, Golden 6-Rule Audit, DirectLabel, Group UnitScale, Wan Copy, HiddenRow IC-W001)', () => {
  it('enforces IC-E007 BEFORE reading Value2 when selection exceeds 10,000 rows or 20 series', () => {
    let valueRead = false;
    const sel: any = {
      Address: '$A$1:$B$15000',
      MergeCells: false,
      Row: 1,
      Column: 1,
      Rows: { Count: 15000 },
      Columns: { Count: 2 },
      get Value2() {
        valueRead = true;
        return [['A', 'B']];
      }
    };
    const ws: any = { Name: 'BigData', UsedRange: { Row: 1, Column: 1, Rows: { Count: 15000 }, Columns: { Count: 2 } } };
    const wb: any = { Worksheets: { Count: 1, Item: () => ws } };

    const res = createWpsChartFromSelection(wb, ws, sel, {
      chartType: 'pareto',
      confirmPerformanceLimit: () => false
    });
    expect(res.success).toBe(false);
    expect(res.errorCode).toBe('IC-E007');
    expect(valueRead).toBe(false);
  });

  it('audits Golden 6 Rules (placeholder title + large axis >=10000) and applies Rule 4 direct labels safely', () => {
    const linePts = [
      { HasDataLabel: false, DataLabel: { ShowSeriesName: false, ShowValue: false } },
      { HasDataLabel: false, DataLabel: { ShowSeriesName: false, ShowValue: false } }
    ];
    const series1: any = {
      HasDataLabels: false,
      Points: (i?: number) => (typeof i === 'number' ? linePts[i - 1] : { Count: linePts.length })
    };
    const mockChart: any = {
      ChartType: 4, // 2D Line
      HasTitle: true,
      HasLegend: true,
      Legend: { Position: -4160 },
      ChartTitle: { Text: '图表标题', Format: { TextFrame2: { TextRange: { Font: { NameFarEast: 'Microsoft YaHei UI', Bold: 1 } } } } },
      ChartArea: { Format: { Line: { Visible: 0 } } },
      PlotArea: { Format: { Line: { Visible: 0 } } },
      Axes: (t: number) =>
        t === 2
          ? { MaximumScale: 250000, TickLabels: { NumberFormat: 'General' }, HasMajorGridlines: false }
          : { MajorTickMark: -4142 },
      SeriesCollection: (i?: number) => (typeof i === 'number' ? series1 : { Count: 1 })
    };

    const report = auditWpsChart(mockChart);
    expect(report.items.find((x) => x.id === 'rule_1_title_conclusion')?.passed).toBe(false);
    expect(report.items.find((x) => x.id === 'rule_5_number_scale')?.passed).toBe(false);

    const dlRes = applyWpsDirectLabels({ Chart: mockChart, ShapeRange: { AlternativeText: '' } });
    expect(dlRes.success).toBe(true);
    expect(linePts[1].HasDataLabel).toBe(true);
    expect(linePts[1].DataLabel.ShowSeriesName).toBe(true);
    expect(mockChart.HasLegend).toBe(false);

    // Reject Area chart for auto direct labeling
    mockChart.ChartType = 76;
    const areaRes = applyWpsDirectLabels({ Chart: mockChart, ShapeRange: { AlternativeText: '' } });
    expect(areaRes.success).toBe(false);
    expect(areaRes.errorCode).toBe('IC-E006');
  });

  it('applies K/M unit scale across entire ChartGroup and builds non-destructive Chinese 万 scaled copy', () => {
    const makeChart = () => {
      const valAx = { TickLabels: { NumberFormat: 'General' } };
      const s1: any = { Name: '营收', XValues: ['Q1', 'Q2'], Values: [120000, 250000], HasDataLabels: true, DataLabels: { NumberFormat: 'General' } };
      return {
        Left: 20,
        Top: 20,
        Width: 400,
        Height: 260,
        ShapeRange: { AlternativeText: '' },
        Chart: {
          ChartType: 51,
          HasTitle: true,
          ChartTitle: { Text: '季度营收' },
          Axes: () => valAx,
          SeriesCollection: (i?: number) => (typeof i === 'number' ? s1 : { Count: 1 })
        }
      };
    };

    const g1 = makeChart();
    const g2 = makeChart();
    const grpRes = applyWpsUnitScaleToGroup([g1, g2], 'K');
    expect(grpRes.success).toBe(true);
    expect(g1.Chart.Axes().TickLabels.NumberFormat).toBe('0.0,"K"');
    expect(g2.Chart.Axes().TickLabels.NumberFormat).toBe('0.0,"K"');

    // Chinese 万 scaled copy
    const createdCharts: any[] = [];
    const makeWs = (name: string) => ({
      Name: name,
      Cells: { Item: (r: number, c: number) => ({ _r: r, _c: c, Value2: null }) },
      Range: () => ({
        Address: '$A$1:$B$3',
        MergeCells: false,
        HasFormula: false,
        Value2: null,
        Interior: { Color: 0 },
        Font: { Name: '', Size: 9, Bold: false, Color: 0 }
      }),
      ChartObjects: () => ({
        Count: createdCharts.length,
        Add: () => {
          const c: any = {
            ShapeRange: { AlternativeText: '' },
            Chart: {
              ChartType: 51,
              HasTitle: false,
              HasLegend: false,
              ChartTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Name: '', NameFarEast: '', Size: 12, Bold: 0, Fill: { ForeColor: { RGB: 0 } } } } } } },
              ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 0 }, TextFrame2: { TextRange: { Font: { Name: '', NameFarEast: '', Size: 9, Fill: { ForeColor: { RGB: 0 } } } } } } },
              PlotArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 0 } } },
              Axes: () => ({ HasTitle: false, AxisTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Name: '', NameFarEast: '', Size: 9, Fill: { ForeColor: { RGB: 0 } } } } } } }, HasMajorGridlines: false, TickLabels: { NumberFormat: '', Font: { Name: '', Size: 9, Color: 0 } }, Format: { Line: { Visible: 0, ForeColor: { RGB: 0 }, Weight: 0 } } }),
              SetSourceData: () => {},
              SeriesCollection: () => ({ Format: { Fill: { ForeColor: { RGB: 0 } } }, HasDataLabels: false, DataLabels: () => ({ Format: { TextFrame2: { TextRange: { Font: { Name: '', Size: 9, Fill: { ForeColor: { RGB: 0 } } } } } } }) })
            }
          };
          createdCharts.push(c);
          return c;
        }
      })
    });
    const ws = makeWs('数据');
    const auxWs = makeWs('_InkCraft_Data');
    const wb: any = { Worksheets: { Count: 2, Item: (i: number) => (i === 1 ? ws : auxWs), Add: () => auxWs } };

    const wanRes = createWpsWanScaledChartCopy(wb, ws, g1, 'fluent_modern');
    expect(wanRes.success, wanRes.message).toBe(true);
    expect(createdCharts.length).toBe(1);
    expect(g1.Chart.SeriesCollection(1).Values).toEqual([120000, 250000]); // original untouched
  });

  it('emits explicit IC-W001 warning in WPS when includeHiddenRows=false but host Rows.Hidden API is unavailable', () => {
    const ws: any = {
      Name: 'Sheet1',
      Cells: { Item: (r: number, c: number) => ({ _r: r, _c: c, Value2: null }) },
      Range: (a?: any, b?: any) => ({
        Address: a && b ? `$C${a._r}:$D${b._r}` : '$A$1:$B$3',
        MergeCells: false,
        HasFormula: false,
        Value2: a ? null : [['类别', '值'], ['A', 10], ['B', 20]],
        Interior: { Color: 0 },
        Font: { Name: '', Size: 9, Bold: false, Color: 0 }
      }),
      ChartObjects: () => ({
        Count: 0,
        Add: () => ({
          ShapeRange: { AlternativeText: '' },
          Chart: {
            ChartType: 57,
            HasTitle: false,
            HasLegend: false,
            ChartTitle: { Text: '', Format: { TextFrame2: { TextRange: { Font: { Name: '', NameFarEast: '', Size: 12, Bold: 0, Fill: { ForeColor: { RGB: 0 } } } } } } },
            ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 0 }, TextFrame2: { TextRange: { Font: { Name: '', NameFarEast: '', Size: 9, Fill: { ForeColor: { RGB: 0 } } } } } } },
            PlotArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 0 } } },
            Axes: () => ({ HasMajorGridlines: false, TickLabels: { Font: { Name: '', Size: 9, Color: 0 } }, Format: { Line: { Visible: 0, ForeColor: { RGB: 0 }, Weight: 0 } } }),
            ChartGroups: () => ({ GapWidth: 100 }),
            SetSourceData: () => {},
            SeriesCollection: (i?: number) => (typeof i === 'number' ? { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 0 } }, HasDataLabels: false, DataLabels: () => ({ Format: { TextFrame2: { TextRange: { Font: { Name: '', Size: 9, Fill: { ForeColor: { RGB: 0 } } } } } } }) } : { Count: 0 })
          }
        })
      })
    };
    const wb: any = { Worksheets: { Count: 1, Item: () => ws, Add: () => ws } };
    const res = createWpsChartFromSelection(wb, ws, ws.Range(), { chartType: 'bar_reverse', includeHiddenRows: false, auxMode: 'sameSheetRight' });
    expect(res.success, res.message).toBe(true);
    expect(res.warnings?.some((w) => w.includes('IC-W001'))).toBe(true);
  });

  it('uses unified GitHub repository URL https://github.com/Andyang127/InkCraft-for-Excel (without .git) across UI and installer', () => {
    for (const rel of [
      'installer/InkCraft.iss',
      'src/InkCraft.Excel/Dialogs/AboutDialog.xaml.cs',
      'src/InkCraft.Excel/Dialogs/SettingsDialog.xaml.cs',
      'src/InkCraft.Wps/src/about.ts',
      'src/InkCraft.Wps/src/settings.ts',
      'src/InkCraft.Wps/src/taskpane.ts'
    ]) {
      const content = fs.readFileSync(path.join(REPO_ROOT, rel), 'utf8');
      expect(content, `${rel} must reference InkCraft-for-Excel`).toContain('https://github.com/Andyang127/InkCraft-for-Excel');
      expect(content, `${rel} must not include .git suffix`).not.toContain('InkCraft-for-Excel.git');
    }
  });
});
