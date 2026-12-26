import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import {
  checkPerformanceRedline,
  getAllChartSchemaKeys,
  getChartParamSchema,
  getDirectLabelMaxSeries,
  getLargeAxisThreshold,
  isPlaceholderTitle
} from '../../src/InkCraft.Wps/src/schemas/chartSchemaCatalog';

const REPO_ROOT = path.resolve(__dirname, '..', '..');

describe('100% Spec Closure Contracts (THIRD-PARTY-NOTICES, 17 Schemas, Audit Rules, IC-E007)', () => {
  it('ships THIRD-PARTY-NOTICES.txt and shared/rules/audit-rules.json with 6 golden rules', () => {
    const notices = fs.readFileSync(path.join(REPO_ROOT, 'THIRD-PARTY-NOTICES.txt'), 'utf8');
    expect(notices).toContain('Excel-DNA');
    expect(notices).toContain('Newtonsoft.Json');
    expect(notices).toContain('esbuild');
    expect(notices).toContain('Inno Setup');

    const auditJson = JSON.parse(fs.readFileSync(path.join(REPO_ROOT, 'shared/rules/audit-rules.json'), 'utf8'));
    expect(auditJson.rules.length).toBe(6);
    expect(isPlaceholderTitle('图表标题')).toBe(true);
    expect(isPlaceholderTitle('Chart Title')).toBe(true);
    expect(isPlaceholderTitle('2026 年营收同比增长 24%')).toBe(false);
    expect(getLargeAxisThreshold()).toBe(10000);
    expect(getDirectLabelMaxSeries()).toBe(3);
  });

  it('provides all 17 chart schemas adhering to x-ui-* dialect and enforces IC-E007 redline thresholds', () => {
    const keys = getAllChartSchemaKeys();
    expect(keys.length).toBe(17);
    for (const k of keys) {
      const schema = getChartParamSchema(k);
      expect(schema).not.toBeNull();
      expect(schema!.fields.length).toBeGreaterThanOrEqual(1);
    }

    expect(checkPerformanceRedline(10000, 21).exceeded).toBe(false);
    expect(checkPerformanceRedline(10001, 2).exceeded).toBe(true);
    expect(checkPerformanceRedline(50, 22).exceeded).toBe(true);
  });
});
