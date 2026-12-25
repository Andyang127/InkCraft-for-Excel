import { describe, expect, it } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import { calculateGauge } from '../../src/InkCraft.Wps/src/charts/gauge';
import { calculateBullet } from '../../src/InkCraft.Wps/src/charts/bullet';
import { calculateMekko } from '../../src/InkCraft.Wps/src/charts/mekko';
import { calculateRose } from '../../src/InkCraft.Wps/src/charts/rose';
import { calculateWaffle } from '../../src/InkCraft.Wps/src/charts/waffle';
import { calculatePanelLayout } from '../../src/InkCraft.Wps/src/charts/panel';

const fixturesDir = path.resolve(__dirname, '../../shared/test-cases');
const loadJson = (name: string) => JSON.parse(fs.readFileSync(path.join(fixturesDir, name), 'utf8'));

describe('PoC-8 derived chart parity against shared/test-cases', () => {
  it('calculateGauge matches all benchmark cases', () => {
    for (const c of loadJson('gauge.json').cases) {
      const res = calculateGauge(c.input);
      expect(res.success, c.name).toBe(c.expected.success);
      if (!c.expected.success) {
        expect(res.errorCode, c.name).toBe(c.expected.errorCode);
        continue;
      }
      const v = res.value!;
      expect(v.clampedPct, c.name).toBeCloseTo(c.expected.clampedPct, 9);
      expect(v.pointerSlices.reduce((a, b) => a + b, 0)).toBeCloseTo(200, 9);
      expect(v.donutSlices.reduce((a, b) => a + b, 0)).toBeCloseTo(200, 9);
      c.expected.pointerSlices.forEach((p: number, i: number) => expect(v.pointerSlices[i]).toBeCloseTo(p, 9));
      if (c.expected.donutSlices) {
        c.expected.donutSlices.forEach((d: number, i: number) => expect(v.donutSlices[i]).toBeCloseTo(d, 9));
      }
      expect(res.warnings.map((w) => w.code)).toEqual(c.expected.warnings);
    }
  });

  it('calculateBullet matches all benchmark cases', () => {
    for (const c of loadJson('bullet.json').cases) {
      const res = calculateBullet(c.items);
      expect(res.success, c.name).toBe(c.expected.success);
      if (!c.expected.success) {
        expect(res.errorCode, c.name).toBe(c.expected.errorCode);
        continue;
      }
      expect(res.value!.axisMax, c.name).toBeCloseTo(c.expected.axisMax, 9);
      c.expected.bandWidths.forEach((eb: number[], i: number) => {
        const row = res.value!.rows[i];
        expect(row.band1Width).toBeCloseTo(eb[0], 9);
        expect(row.band2Width).toBeCloseTo(eb[1], 9);
        expect(row.band3Width).toBeCloseTo(eb[2], 9);
      });
    }
  });

  it('calculateMekko matches all benchmark cases', () => {
    for (const c of loadJson('mekko.json').cases) {
      const res = calculateMekko(c.items);
      expect(res.success, c.name).toBe(c.expected.success);
      if (!c.expected.success) {
        expect(res.errorCode, c.name).toBe(c.expected.errorCode);
        continue;
      }
      expect(res.value!.matrixRows.length).toBe(c.expected.totalRows);
      expect(res.value!.categories.map((x) => x.rowCount)).toEqual(c.expected.rowAllocations);
      if (c.expected.activeNames) {
        expect(res.value!.categories.map((x) => x.name)).toEqual(c.expected.activeNames);
      }
      expect(res.warnings.map((w) => w.code)).toEqual(c.expected.warnings);
    }
  });

  it('calculateRose matches all benchmark cases', () => {
    for (const c of loadJson('rose.json').cases) {
      const res = calculateRose(c.items, c.options);
      expect(res.success, c.name).toBe(c.expected.success);
      if (!c.expected.success) {
        expect(res.errorCode, c.name).toBe(c.expected.errorCode);
        continue;
      }
      expect(res.value!.vertices.length).toBe(c.expected.totalVertices);
      expect(res.value!.vertices.filter((v) => v.isSectorDivider && v.radius === 0).length).toBe(c.expected.dividerZeroCount);
      c.expected.sectorRadii.forEach((r: number, i: number) => expect(res.value!.sectors[i].radius).toBeCloseTo(r, 9));
    }
  });

  it('calculateWaffle matches all benchmark cases', () => {
    for (const c of loadJson('waffle.json').cases) {
      const res = calculateWaffle(c.pct);
      expect(res.success, c.name).toBe(c.expected.success);
      if (!c.expected.success) {
        expect(res.errorCode, c.name).toBe(c.expected.errorCode);
        continue;
      }
      expect(res.value!.highlightCount).toBe(c.expected.highlightCount);
      expect(res.value!.grid[9][0]).toBe(c.expected.bottomLeftValue);
      expect(res.value!.grid[0][9]).toBe(c.expected.topRightValue);
    }
  });

  it('calculatePanelLayout matches all benchmark cases', () => {
    for (const c of loadJson('panel.json').cases) {
      const res = calculatePanelLayout(c.xValues, c.series);
      expect(res.success, c.name).toBe(c.expected.success);
      if (!c.expected.success) {
        expect(res.errorCode, c.name).toBe(c.expected.errorCode);
        continue;
      }
      expect(res.value!.gridCols).toBe(c.expected.gridCols);
      expect(res.value!.gridRows).toBe(c.expected.gridRows);
      expect(res.value!.yMin).toBeCloseTo(c.expected.yMin, 9);
      expect(res.value!.yMax).toBeCloseTo(c.expected.yMax, 9);
    }
  });
});
