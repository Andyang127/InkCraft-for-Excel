import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type ChartWarning, type SeriesRoleEntry } from './types';

export interface MekkoItemInput {
  name: string;
  width: number;
  height: number;
}

export interface MekkoCategoryAllocation {
  name: string;
  widthSharePct: number;
  height: number;
  rowCount: number;
}

export interface MekkoPlan {
  categories: MekkoCategoryAllocation[];
  matrixRows: number[][];
}

export function calculateMekko(items: MekkoItemInput[]): ChartCalculationResult<MekkoPlan> {
  if (!items || items.length === 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '不等宽柱形图缺少有效数据。');
  }

  const active: MekkoItemInput[] = [];
  const warnings: ChartWarning[] = [];
  let totalWidth = 0;

  for (const item of items) {
    if (!Number.isFinite(item.width) || !Number.isFinite(item.height) || item.width < 0 || item.height < 0) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `分类「${item.name}」宽度与高度必须为非负有限数。`);
    }
    if (item.width === 0) {
      warnings.push({ code: ErrorCodes.BoundaryDegradationWarning, message: `分类「${item.name}」宽度份额为 0，已跳过。` });
      continue;
    }
    active.push(item);
    totalWidth += item.width;
  }

  if (totalWidth <= 0 || active.length === 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '不等宽柱形图宽度总和必须大于 0。');
  }

  const totalRows = 100;
  const exact = active.map((a) => (a.width / totalWidth) * totalRows);
  const floors = exact.map((v) => Math.floor(v));
  const remainders = exact.map((v, idx) => ({ idx, rem: v - floors[idx] }));
  const missing = totalRows - floors.reduce((a, b) => a + b, 0);

  remainders
    .sort((a, b) => (b.rem !== a.rem ? b.rem - a.rem : a.idx - b.idx))
    .slice(0, missing)
    .forEach((r) => {
      floors[r.idx]++;
    });

  const categories: MekkoCategoryAllocation[] = [];
  const roles: SeriesRoleEntry[] = [];
  for (let c = 0; c < active.length; c++) {
    categories.push({
      name: active[c].name,
      widthSharePct: exact[c],
      height: active[c].height,
      rowCount: floors[c]
    });
    roles.push({ index: c + 1, role: 'primary' });
  }

  const matrixRows: number[][] = [];
  for (let c = 0; c < active.length; c++) {
    for (let r = 0; r < floors[c]; r++) {
      const row = new Array<number>(active.length).fill(0);
      row[c] = active[c].height;
      matrixRows.push(row);
    }
  }

  return calcOk({ categories, matrixRows }, roles, warnings);
}
