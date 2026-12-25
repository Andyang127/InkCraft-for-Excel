import { describe, expect, it } from 'vitest';
import { resolveTaskPaneViewState } from '../../src/InkCraft.Wps/src/taskpaneState';

describe('Task 6: Three-state TaskPane view-model reducer (TS)', () => {
  it('returns range mode on passive sync with ZERO Range.Value2 IPC reads', () => {
    let value2ReadCount = 0;
    const range: any = {
      Address: '$A$1:$C$10',
      Rows: { Count: 10 },
      Columns: { Count: 3 },
      Worksheet: { Name: 'Sales' },
      get Value2() {
        value2ReadCount++;
        return [['A']];
      }
    };
    const app: any = {
      ActiveChart: null,
      Selection: range,
      ActiveSheet: { Name: 'Sales', UsedRange: range },
      Intersect: () => range
    };

    const state = resolveTaskPaneViewState(app);
    expect(state.mode).toBe('range');
    expect(state.rows).toBe(10);
    expect(state.cols).toBe(3);
    expect(value2ReadCount).toBe(0);
  });

  it('returns inkcraft_chart mode with metadata when ActiveChart carries <!--INKCRAFT:{...}-->', () => {
    const app: any = {
      ActiveChart: {
        Name: 'Chart 1',
        ChartType: 57,
        Parent: {
          ShapeRange: {
            AlternativeText:
              '<!--INKCRAFT:{"schemaVersion":1,"id":"IC_BAR_1","objectModel":"Chart","chartType":"bar_reverse","sourceSheet":{"name":"Sales"},"sourceRange":"$A$1:$B$4","auxMode":"dedicatedSheet","auxSheet":{"name":"_InkCraft_Data"},"auxRange":"$A$1:$B$5","refreshMode":"staticSnapshot","themeId":"academic_okabe","canvasPreset":"ppt_widescreen","seriesRoles":[{"index":1,"role":"primary"}],"degradedFlags":[]}-->'
          }
        }
      },
      ActiveSheet: { Name: 'Sales' }
    };

    const state = resolveTaskPaneViewState(app);
    expect(state.mode).toBe('inkcraft_chart');
    expect(state.meta?.chartType).toBe('bar_reverse');
    expect(state.meta?.themeId).toBe('academic_okabe');
    expect(state.meta?.canvasPreset).toBe('ppt_widescreen');
  });

  it('returns native_chart mode with 6-rule audit report when ActiveChart has no InkCraft metadata', () => {
    const app: any = {
      ActiveChart: {
        Name: 'RawChart',
        ChartType: 51,
        HasTitle: false,
        HasLegend: true,
        Parent: { ShapeRange: { AlternativeText: '' } },
        SeriesCollection: () => ({ Count: 1 })
      },
      ActiveSheet: { Name: 'Sheet1' }
    };

    const state = resolveTaskPaneViewState(app);
    expect(state.mode).toBe('native_chart');
    expect(state.auditReport?.items).toHaveLength(6);
    expect(state.auditReport!.passCount).toBeLessThan(6);
  });
});
