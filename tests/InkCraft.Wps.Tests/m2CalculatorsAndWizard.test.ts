import { describe, expect, it } from 'vitest';
import fixture from '../../shared/test-cases/m2-derived.json';
import { calculateSlope } from '../../src/InkCraft.Wps/src/charts/slope';
import { calculateStep } from '../../src/InkCraft.Wps/src/charts/step';
import { getDecisionTreeGoals, recommendCharts } from '../../src/InkCraft.Wps/src/wizard/decisionTreeEngine';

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

  it('DecisionTreeEngine loads all 7 goals and recommends charts with column hints', () => {
    const goals = getDecisionTreeGoals();
    expect(goals).toHaveLength(7);
    const recs = recommendCharts('kpi_quality', 1);
    expect(recs.some((r) => r.key === 'bullet' && r.requiredColumnsHint.length > 0)).toBe(true);
  });
});
