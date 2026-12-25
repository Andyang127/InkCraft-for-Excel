import { describe, expect, it } from 'vitest';
import fixture from '../../shared/test-cases/m2-derived.json';
import { calculateSlope } from '../../src/InkCraft.Wps/src/charts/slope';
import { calculateStep } from '../../src/InkCraft.Wps/src/charts/step';
import { renderChartSchematicSvg } from '../../src/InkCraft.Wps/src/ui/chartSchematicSvg';
import {
  evaluateWizardSelectionMatch,
  getDecisionTreeGoals,
  recommendCharts,
  searchWizardCharts
} from '../../src/InkCraft.Wps/src/wizard/decisionTreeEngine';

describe('M2 Calculators (Slope, Step) & DecisionTreeEngine Parity', () => {
  it('Slope and Step calculators match shared fixtures within 1e-9', () => {
    for (const tc of fixture.slopeCases) {
      const res = calculateSlope(tc.items);
      expect(res.success, tc.id).toBe(tc.expected.success);
      if (!res.success) {
        expect(res.errorCode, tc.id).toBe(tc.expected.errorCode);
        continue;
      }
      expect(res.value!.items.map((i) => i.delta)).toEqual(tc.expected.deltas);
      expect(res.value!.items.map((i) => i.direction)).toEqual(tc.expected.directions);
    }

    for (const tc of fixture.stepCases) {
      const res = calculateStep(tc.points, { mode: tc.mode as 'step-after' | 'step-before' });
      expect(res.success, tc.id).toBe(tc.expected.success);
      if (!res.success) {
        expect(res.errorCode, tc.id).toBe(tc.expected.errorCode);
        continue;
      }
      expect(res.value!.expandedPoints.map((p) => p.x)).toEqual(tc.expected.xs);
      expect(res.value!.expandedPoints.map((p) => p.y)).toEqual(tc.expected.ys);
    }
  });

  it('DecisionTreeEngine loads all 7 goals, searches by natural aliases, and evaluates selection compatibility', () => {
    const goals = getDecisionTreeGoals();
    expect(goals).toHaveLength(7);
    const recs = recommendCharts('kpi_quality', 1);
    expect(recs.some((r) => r.key === 'bullet' && r.requiredColumnsHint.length > 0)).toBe(true);

    expect(searchWizardCharts('二八').some((r) => r.key === 'pareto')).toBe(true);
    expect(searchWizardCharts('蝴蝶').some((r) => r.key === 'tornado')).toBe(true);

    const match3 = evaluateWizardSelectionMatch('slope', { hasSelection: true, totalRows: 8, totalCols: 3, numericCols: 2 });
    expect(match3.isCompatible).toBe(true);
    const mismatchBullet = evaluateWizardSelectionMatch('bullet', { hasSelection: true, totalRows: 8, totalCols: 3, numericCols: 2 });
    expect(mismatchBullet.isCompatible).toBe(false);
    const emptyMatch = evaluateWizardSelectionMatch('pareto', { hasSelection: false, totalRows: 0, totalCols: 0, numericCols: 0 });
    expect(emptyMatch.isCompatible).toBe(false);
  });

  it('renders crisp vector SVG chart schematics for all 17 InkCraft charts plus native fallback', () => {
    const keys = [
      'pareto', 'histogram', 'boxplot', 'spc',
      'gantt', 'dumbbell', 'tornado', 'quadrant', 'lollipop',
      'slope', 'step', 'bullet', 'gauge', 'mekko', 'waffle', 'rose', 'panel'
    ];
    for (const k of keys) {
      const svg = renderChartSchematicSvg(k);
      expect(svg, `Missing SVG schematic for ${k}`).toContain('<svg');
      expect(svg, `Empty SVG schematic for ${k}`).toContain('viewBox="0 0 160 92"');
    }
    expect(renderChartSchematicSvg('native_line')).toContain('<svg');
  });
});
