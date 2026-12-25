import { describe, expect, it } from 'vitest';
import paretoFixture from '../../shared/test-cases/pareto.json';
import spcFixture from '../../shared/test-cases/spc.json';
import { calculatePareto } from '../../src/InkCraft.Wps/src/charts/pareto';
import { calculateSpc } from '../../src/InkCraft.Wps/src/charts/spc';

describe('M1 Statistical Calculators Parity (Pareto & SPC)', () => {
  it('Pareto matches shared fixtures within 1e-9', () => {
    for (const tc of paretoFixture.cases) {
      const res = calculatePareto(tc.items);
      expect(res.success, tc.id).toBe(tc.expected.success);
      if (!res.success) {
        expect(res.errorCode, tc.id).toBe(tc.expected.errorCode);
        continue;
      }
      const plan = res.value!;
      expect(plan.total).toBeCloseTo(tc.expected.total!, 9);
      expect(plan.items.map((i) => i.category)).toEqual(tc.expected.categories);
      tc.expected.values!.forEach((v, idx) => {
        expect(plan.items[idx].value).toBeCloseTo(v, 9);
        expect(plan.items[idx].cumulativeRatio).toBeCloseTo(tc.expected.cumulativeRatios![idx], 9);
      });
      expect(res.seriesRoles.some((r) => r.role === 'referenceLine')).toBe(true);
    }
  });

  it('SPC I-MR and 3-sigma match shared fixtures within 1e-9', () => {
    for (const tc of spcFixture.cases) {
      const res = calculateSpc(tc.points, {
        mode: tc.mode as 'IMR' | 'ThreeSigma',
        clampLclToZero: tc.clampLclToZero,
        includeMrChart: tc.includeMrChart
      });
      expect(res.success, tc.id).toBe(tc.expected.success);
      if (!res.success) {
        expect(res.errorCode, tc.id).toBe(tc.expected.errorCode);
        continue;
      }
      const plan = res.value!;
      expect(plan.points.length).toBe(tc.expected.validCount);
      expect(plan.cl).toBeCloseTo(tc.expected.cl!, 9);
      expect(plan.ucl).toBeCloseTo(tc.expected.ucl!, 9);
      expect(plan.lcl).toBeCloseTo(tc.expected.lcl!, 9);
      if (tc.expected.mrBar !== undefined) expect(plan.mrBar).toBeCloseTo(tc.expected.mrBar, 9);
      if (tc.expected.uclMr !== undefined) expect(plan.uclMr).toBeCloseTo(tc.expected.uclMr, 9);
      if (tc.expected.outlierIndices !== undefined) {
        expect(plan.outlierIndices).toEqual(tc.expected.outlierIndices);
      }
      for (const wc of tc.expected.warningCodes ?? []) {
        expect(res.warnings.some((w) => w.code === wc), `${tc.id} warning ${wc}`).toBe(true);
      }
    }
  });
});
