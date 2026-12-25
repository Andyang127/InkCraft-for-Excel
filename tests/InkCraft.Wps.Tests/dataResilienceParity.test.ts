import { describe, expect, it } from 'vitest';
import fixture from '../../shared/test-cases/data-resilience.json';
import { computeGridFingerprint, sanitizeTable } from '../../src/InkCraft.Wps/src/data/dataSanitizer';
import { detectRangeChange } from '../../src/InkCraft.Wps/src/data/dynamicRangeExpander';

describe('DataSanitizer & DynamicRangeExpander parity (TS)', () => {
  it('matches all shared sanitizeCases and produces deterministic 16-hex fingerprints', () => {
    for (const tc of fixture.sanitizeCases) {
      const res = sanitizeTable(tc.grid, {
        hasHeader: tc.hasHeader,
        numericColumns: tc.numericCols,
        minCleanRows: tc.minCleanRows
      });

      expect(res.success, `Case ${tc.id}`).toBe(tc.expected.success);
      if (!res.success) {
        expect(res.errorCode).toBe(tc.expected.errorCode);
        continue;
      }
      expect(res.cleanRows).toHaveLength(tc.expected.cleanRowCount!);
      expect(res.errorCellCount).toBe(tc.expected.errorCellCount);
      expect(res.textInNumericCount).toBe(tc.expected.textInNumericCount);
      expect(res.fingerprint).toMatch(/^[0-9a-f]{16}$/);
      for (const wc of tc.expected.warningCodes ?? []) {
        expect(res.warnings.some((w) => w.code === wc)).toBe(true);
      }
    }

    const fp1 = computeGridFingerprint([['A', 10], ['B', 20]]);
    const fp2 = computeGridFingerprint([['A', 10], ['B', 20.5]]);
    expect(fp1).toMatch(/^[0-9a-f]{16}$/);
    expect(fp1).not.toBe(fp2);

    // Cross-language canonical FNV-1a parity (exact hex match with C# InkCraft.Core.Data.DataSanitizer)
    for (const fpCase of fixture.fingerprintParityCases) {
      expect(computeGridFingerprint(fpCase.grid), `Fingerprint parity case ${fpCase.id}`).toBe(fpCase.expectedFingerprint);
    }
  });

  it('matches all shared expandCases (contiguous expand, footer isolation, shrink, empty)', () => {
    for (const tc of fixture.expandCases) {
      const plan = detectRangeChange(tc.previous, tc.probeWindow, tc.probeTopRow, tc.probeLeftCol);
      expect(plan.status, `Case ${tc.id}`).toBe(tc.expected.status);
      expect(plan.newRect.rows, `Case ${tc.id}`).toBe(tc.expected.newRows);
      expect(plan.addedRows, `Case ${tc.id}`).toBe(tc.expected.addedRows);
      expect(plan.removedRows, `Case ${tc.id}`).toBe(tc.expected.removedRows);
    }
  });
});
