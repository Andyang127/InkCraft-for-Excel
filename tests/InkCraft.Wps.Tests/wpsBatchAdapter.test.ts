import { describe, expect, it } from 'vitest';
import { readSelectionBatched, type WpsAppLike } from '../../src/InkCraft.Wps/src/wpsBatchAdapter';

describe('wpsBatchAdapter', () => {
  it('readsSelectionViaSingleValue2Call_NeverCellByCell', () => {
    let value2Calls = 0;
    let cellsCalls = 0;

    const fakeRange = {
      Address: '$A$1:$B$3',
      Rows: { Count: 3 },
      Columns: { Count: 2 },
      Worksheet: { Name: '销售表' },
      get Value2() {
        value2Calls++;
        return [
          ['项目', '数值'],
          ['A', 10],
          ['B', 20]
        ];
      },
      Cells() {
        cellsCalls++;
        throw new Error('Cell-by-cell IPC calls are forbidden');
      }
    };

    const app: WpsAppLike = {
      ActiveChart: null,
      Selection: fakeRange,
      ActiveSheet: { UsedRange: fakeRange },
      Intersect: () => fakeRange
    };

    const snap = readSelectionBatched(app);
    expect(snap.kind).toBe('Range');
    expect(snap.sheetName).toBe('销售表');
    expect(snap.rows).toBe(3);
    expect(snap.cols).toBe(2);
    expect(value2Calls).toBe(1);
    expect(cellsCalls).toBe(0);
  });
});
