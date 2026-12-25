import { describe, expect, it } from 'vitest';
import fixture from '../../shared/test-cases/m1-derived.json';
import { calculateDumbbell } from '../../src/InkCraft.Wps/src/charts/dumbbell';
import { calculateGantt } from '../../src/InkCraft.Wps/src/charts/gantt';
import { calculateLollipop } from '../../src/InkCraft.Wps/src/charts/lollipop';
import { calculateQuadrant } from '../../src/InkCraft.Wps/src/charts/quadrant';
import { calculateTornado } from '../../src/InkCraft.Wps/src/charts/tornado';

describe('M1 High-Frequency Derived Calculators Parity (TS)', () => {
  it('Gantt matches shared fixtures', () => {
    for (const tc of fixture.ganttCases) {
      const res = calculateGantt(tc.tasks);
      expect(res.success, tc.id).toBe(tc.expected.success);
      if (!res.success) {
        expect(res.errorCode, tc.id).toBe(tc.expected.errorCode);
        continue;
      }
      expect(res.value!.minStartSerial).toBeCloseTo(tc.expected.minStartSerial!, 9);
      expect(res.value!.maxEndSerial).toBeCloseTo(tc.expected.maxEndSerial!, 9);
      expect(res.value!.tasks.map((t) => t.durationDays)).toEqual(tc.expected.durations);
      expect(res.value!.tasks.map((t) => t.offsetFromMin)).toEqual(tc.expected.offsets);
      expect(res.seriesRoles.some((r) => r.role === 'transparentSpacer')).toBe(true);
    }
  });

  it('Dumbbell, Tornado, Quadrant, and Lollipop match shared fixtures', () => {
    for (const tc of fixture.dumbbellCases) {
      const res = calculateDumbbell(tc.items.map((x) => ({ name: x.name, preValue: x.pre, postValue: x.post })));
      expect(res.success, tc.id).toBe(true);
      expect(res.value!.items.map((i) => i.positiveDelta)).toEqual(tc.expected.posDeltas);
      expect(res.value!.items.map((i) => i.negativeDelta)).toEqual(tc.expected.negDeltas);
      expect(res.seriesRoles.some((r) => r.role === 'labelHelper')).toBe(true);
    }

    for (const tc of fixture.tornadoCases) {
      const res = calculateTornado(tc.items);
      expect(res.success, tc.id).toBe(tc.expected.success);
      if (!res.success) {
        expect(res.errorCode, tc.id).toBe(tc.expected.errorCode);
        continue;
      }
      expect(res.value!.maxAbsValue).toBeCloseTo(tc.expected.maxAbs!, 9);
      expect(res.value!.items.map((i) => i.leftNegated)).toEqual(tc.expected.leftNegated);
      expect(res.value!.items.map((i) => i.rightValue)).toEqual(tc.expected.rightValues);
    }

    for (const tc of fixture.quadrantCases) {
      const res = calculateQuadrant(tc.items, { crosshairMode: tc.crosshairMode as 'mean' | 'median' });
      expect(res.success, tc.id).toBe(true);
      expect(res.value!.xCross).toBeCloseTo(tc.expected.xCross, 9);
      expect(res.value!.yCross).toBeCloseTo(tc.expected.yCross, 9);
      if (tc.expected.quadrants) {
        expect(res.value!.points.map((p) => p.quadrant)).toEqual(tc.expected.quadrants);
      }
      expect(res.seriesRoles.some((r) => r.role === 'referenceLine')).toBe(true);
    }

    for (const tc of fixture.lollipopCases) {
      const res = calculateLollipop(tc.items);
      expect(res.success, tc.id).toBe(true);
      expect(res.value!.items.map((i) => i.minusStemError)).toEqual(tc.expected.minusStems);
      expect(res.value!.items.map((i) => i.plusStemError)).toEqual(tc.expected.plusStems);
      expect(res.seriesRoles.some((r) => r.role === 'labelHelper')).toBe(true);
    }
  });
});
