import { describe, expect, it } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { calculateHistogram } from '../../src/InkCraft.Wps/src/charts/histogram';
import { calculateBoxplot } from '../../src/InkCraft.Wps/src/charts/boxplot';

const fixturesDir = path.resolve(__dirname, '../../shared/test-cases');

describe('PoC-2 statistical parity against shared/test-cases', () => {
  it('calculateHistogram matches all shared benchmark cases and emits COUNTIFS', () => {
    const fixture = JSON.parse(fs.readFileSync(path.join(fixturesDir, 'histogram.json'), 'utf8'));
    for (const c of fixture.cases) {
      const res = calculateHistogram(c.values, {
        mode: c.options.mode,
        binCount: c.options.binCount,
        binWidth: c.options.binWidth,
        sourceRangeRef: "'Q1 数据'!$A$2:$A$100"
      });

      expect(res.success, c.name).toBe(c.expected.success);
      if (!c.expected.success) {
        expect(res.errorCode, c.name).toBe(c.expected.errorCode);
        continue;
      }

      const plan = res.value!;
      expect(plan.bins.length, c.name).toBe(c.expected.binCount);
      if (c.expected.binWidth !== undefined) {
        expect(plan.binWidth, c.name).toBeCloseTo(c.expected.binWidth, 9);
      }
      expect(plan.bins.map((b) => b.count), c.name).toEqual(c.expected.counts);
      expect(res.warnings.map((w) => w.code), c.name).toEqual(c.expected.warnings);
      for (const b of plan.bins) {
        expect(b.countIfsFormula.startsWith('=COUNTIFS(')).toBe(true);
        expect(b.countIfsFormula.includes('FREQUENCY')).toBe(false);
      }
    }
  });

  it('calculateBoxplot matches all shared benchmark cases (INC/EXC + Tukey outliers)', () => {
    const fixture = JSON.parse(fs.readFileSync(path.join(fixturesDir, 'boxplot.json'), 'utf8'));
    for (const c of fixture.cases) {
      const res = calculateBoxplot(c.groups, { quartileMode: c.options.quartileMode });
      expect(res.success, c.name).toBe(c.expected.success);
      if (!c.expected.success) {
        expect(res.errorCode, c.name).toBe(c.expected.errorCode);
        continue;
      }

      expect(res.value!.groups.length, c.name).toBe(c.expected.groups.length);
      c.expected.groups.forEach((eg: any, i: number) => {
        const ag = res.value!.groups[i];
        expect(ag.name).toBe(eg.name);
        expect(ag.q1).toBeCloseTo(eg.q1, 9);
        expect(ag.median).toBeCloseTo(eg.median, 9);
        expect(ag.q3).toBeCloseTo(eg.q3, 9);
        expect(ag.mean).toBeCloseTo(eg.mean, 9);
        expect(ag.whiskerLow).toBeCloseTo(eg.whiskerLow, 9);
        expect(ag.whiskerHigh).toBeCloseTo(eg.whiskerHigh, 9);
        expect(ag.outliers.length).toBe(eg.outliers.length);
        eg.outliers.forEach((o: number, j: number) => expect(ag.outliers[j]).toBeCloseTo(o, 9));
      });
    }
  });
});
