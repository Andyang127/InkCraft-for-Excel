import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  buildControlLinkPlan,
  buildDynamicNameEntry,
  buildNaMirrorFormula,
  buildTableName,
  checkNaBreakEligibility,
  needsExcel2016NaGapWarning
} from '../../src/InkCraft.Wps/src/dynamic/dynamicInteractionRules';

const FIXTURE_PATH = path.resolve(__dirname, '../../shared/test-cases/m3-dynamic.json');
const fixtures = JSON.parse(fs.readFileSync(FIXTURE_PATH, 'utf8'));

describe('M3 Isomorphic Dynamic Interaction Rules (TS Parity with C#)', () => {
  it('generates non-volatile INDEX+MATCH dynamic names with proper sheet quoting', () => {
    for (const c of fixtures.dynamicNameCases) {
      const spec = buildDynamicNameEntry(c.sheetName, c.startRow, c.colIndex, c.isNumeric, c.id);
      expect(spec.definedName).toBe(c.expectedName);
      expect(spec.refersToFormula).toBe(c.expectedFormula);
      expect(spec.refersToFormula).not.toContain('OFFSET(');
    }
  });

  it('validates NaBreak chart eligibility, mirror formulas, and Excel 2016 warning threshold', () => {
    for (const c of fixtures.naBreakEligibility) {
      const res = checkNaBreakEligibility(c.xlChartType, c.is3D);
      expect(res.isEligible, c.label).toBe(c.expectedEligible);
      if (!res.isEligible) expect(res.errorCode).toBe('IC-E006');
    }

    for (const f of fixtures.naMirrorFormulas) {
      expect(buildNaMirrorFormula(f.sourceCellRef, f.convertErrorsToNa)).toBe(f.expected);
    }

    expect(needsExcel2016NaGapWarning(16, 4266)).toBe(true);
    expect(needsExcel2016NaGapWarning(16, 17928)).toBe(false);
  });

  it('builds sanitized ListObject table names and universal INDEX+MATCH control-link formulas', () => {
    expect(buildTableName('2026-Q1!')).toBe('InkCraft_Tbl_2026_Q1');
    const plan = buildControlLinkPlan(
      '经营指标',
      { startRow: 1, startCol: 1, rows: 5, cols: 4 },
      ['月份', '营收', '毛利', '净利'],
      '_InkCraft_Data',
      2,
      1
    );
    expect(plan.metricNames).toEqual(['营收', '毛利', '净利']);
    expect(plan.defaultMetric).toBe('营收');
    expect(plan.rowValueFormulas.length).toBe(4);
    expect(plan.rowValueFormulas[0]).toContain('INDEX(');
    expect(plan.rowValueFormulas[0]).toContain('MATCH(');
    expect(plan.validationListFormula).toContain("'经营指标'!$B$1:$D$1");
  });
});
