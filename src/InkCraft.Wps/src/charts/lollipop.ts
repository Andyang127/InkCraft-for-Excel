import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type SeriesRoleEntry } from './types';

export interface LollipopItemInput {
  category: string;
  value: number;
}

export interface LollipopItemRow {
  category: string;
  xIndex: number;
  value: number;
  minusStemError: number;
  plusStemError: number;
}

export interface LollipopPlan {
  minValue: number;
  maxValue: number;
  items: LollipopItemRow[];
}

export function calculateLollipop(items: LollipopItemInput[]): ChartCalculationResult<LollipopPlan> {
  if (!items || items.length === 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '棒棒糖图至少需要 1 项有效分类数据。');
  }

  let minV = 0;
  let maxV = 0;
  const rows: LollipopItemRow[] = [];
  for (let i = 0; i < items.length; i++) {
    const v = items[i].value;
    if (!Number.isFinite(v)) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `棒棒糖图第 ${i + 1} 项含非法数值。`);
    }
    if (v < minV) minV = v;
    if (v > maxV) maxV = v;
    rows.push({
      category: String(items[i].category ?? '').trim() || `项${i + 1}`,
      xIndex: i + 1,
      value: v,
      minusStemError: v > 0 ? v : 0,
      plusStemError: v < 0 ? -v : 0
    });
  }

  const roles: SeriesRoleEntry[] = [
    { index: 1, role: 'primary' },
    { index: 2, role: 'labelHelper' }
  ];

  return calcOk({ minValue: minV, maxValue: maxV, items: rows }, roles);
}
