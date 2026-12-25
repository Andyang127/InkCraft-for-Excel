import { describe, expect, it } from 'vitest';
import { calculateBoxplot } from '../../src/InkCraft.Wps/src/charts/boxplot';
import { getTheme, getThemes, hexToBgr } from '../../src/InkCraft.Wps/src/styling/themeRegistry';
import { restyleWpsChart } from '../../src/InkCraft.Wps/src/styling/wpsChartThemeStyler';
import type { WpsMetadataPayload } from '../../src/InkCraft.Wps/src/poc2/wpsAuxWriter';

describe('ThemeRegistry, Role-Aware Restyler & Negative-Q1 Boxplot (TS)', () => {
  it('loads all 3 themes from shared/rules/themes.json with exact BGR conversion', () => {
    const all = getThemes();
    expect(all.map((t) => t.id)).toEqual(['fluent_modern', 'editorial_slate', 'academic_okabe']);
    const fluent = getTheme('fluent_modern');
    expect(fluent.seriesHex[0]).toBe('#2B88D8');
    expect(hexToBgr('#2B88D8')).toBe(0x00d8882b);
    expect(fluent.seriesRgb[0]).toBe(0x00d8882b);
  });

  it('shifts Boxplot BaselineOffset cleanly when Q1 < 0 while keeping BaseSpacer >= 0', () => {
    const res = calculateBoxplot([{ name: 'Neg', values: [-20, -10, -5, 0, 5] }]);
    expect(res.success).toBe(true);
    const plan = res.value!;
    const g = plan.groups[0];
    expect(plan.baselineOffset).toBeLessThan(0);
    expect(g.baseSpacer).toBeGreaterThanOrEqual(0);
    expect(plan.baselineOffset + g.baseSpacer).toBeCloseTo(g.q1, 9);
    expect(plan.baselineOffset + g.baseSpacer + g.lowerBoxHeight).toBeCloseTo(g.median, 9);
    expect(plan.baselineOffset + g.baseSpacer + g.lowerBoxHeight + g.upperBoxHeight).toBeCloseTo(g.q3, 9);
  });

  it('restyleWpsChart recolors only primary/accent/outlier and strictly protects transparentSpacer/thresholdBand/labelHelper', () => {
    const makeSeries = (fillVis = 1, markerStyle = 8, initialColor = 0x111111) => ({
      MarkerStyle: markerStyle,
      MarkerForegroundColor: initialColor,
      MarkerBackgroundColor: initialColor,
      Format: {
        Fill: { Visible: fillVis, ForeColor: { RGB: initialColor } },
        Line: { Visible: fillVis, ForeColor: { RGB: initialColor }, Weight: 1 }
      }
    });

    const sSpacer = makeSeries(0, -4142, 0x000000);
    const sBand = makeSeries(1, -4142, 0x00bfbfbf);
    const sPrimary = makeSeries(1, 8, 0x000000);
    const sAccent = makeSeries(1, 8, 0x000000);
    const sOutlier = makeSeries(1, 8, 0x000000);
    const sLabel = makeSeries(0, -4142, 0x000000);
    const allSeries = [sSpacer, sBand, sPrimary, sAccent, sOutlier, sLabel];

    const chartObj: any = {
      Width: 480,
      Height: 300,
      Chart: {
        HasTitle: true,
        ChartTitle: { Text: '用户自定义标题', Format: { TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
        SeriesCollection: (i?: number) => (typeof i === 'number' ? allSeries[i - 1] : { Count: allSeries.length }),
        ChartArea: { Format: { Fill: { ForeColor: { RGB: 0 } }, Line: { Visible: 1, ForeColor: { RGB: 0 }, Weight: 1 }, TextFrame2: { TextRange: { Font: { Fill: { ForeColor: { RGB: 0 } } } } } } },
        PlotArea: { Format: { Fill: { Visible: 0 }, Line: { Visible: 0 } } }
      }
    };

    const meta: WpsMetadataPayload = {
      schemaVersion: 1,
      id: 'IC_TEST_ROLE',
      objectModel: 'Chart',
      chartType: 'boxplot',
      sourceSheet: { name: 'S1' },
      sourceRange: 'A1:B10',
      auxMode: 'sameSheetRight',
      auxSheet: { name: 'S1' },
      auxRange: 'D1:G5',
      refreshMode: 'staticSnapshot',
      seriesRoles: [
        { index: 1, role: 'transparentSpacer' },
        { index: 2, role: 'thresholdBand' },
        { index: 3, role: 'primary' },
        { index: 4, role: 'accent' },
        { index: 5, role: 'outlier' },
        { index: 6, role: 'labelHelper' }
      ],
      degradedFlags: []
    };

    restyleWpsChart(chartObj, meta, 'academic_okabe', 'ppt_widescreen');

    const okabe = getTheme('academic_okabe');
    // Protected roles MUST NOT be corrupted
    expect(sSpacer.Format.Fill.Visible).toBe(0);
    expect(sBand.Format.Fill.ForeColor.RGB).toBe(0x00bfbfbf);
    expect(sLabel.MarkerStyle).toBe(-4142);

    // Primary / accent / outlier MUST adopt academic_okabe palette
    expect(sPrimary.Format.Fill.ForeColor.RGB).toBe(okabe.seriesRgb[0]);
    expect(sAccent.Format.Fill.ForeColor.RGB).toBe(okabe.accentRgb[1]);
    expect(sOutlier.MarkerBackgroundColor).toBe(okabe.alertRgb);

    // Preset dimensions applied while keeping user title intact
    expect(chartObj.Width).toBe(560);
    expect(chartObj.Height).toBe(315);
    expect(chartObj.Chart.ChartTitle.Text).toBe('用户自定义标题');
  });
});
