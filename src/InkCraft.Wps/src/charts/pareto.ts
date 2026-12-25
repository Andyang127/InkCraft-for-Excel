import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type SeriesRoleEntry } from './types';

export interface ParetoItemInput {
  category: string;
  value: number;
}

export interface ParetoBarItem {
  category: string;
  value: number;
  cumulativeRatio: number;
  isOthers: boolean;
}

export interface ParetoPlan {
  total: number;
  referenceThreshold: number;
  items: ParetoBarItem[];
}

const OTHERS_TOKENS = new Set(['其他', '其它', 'others']);

export function calculatePareto(items: ParetoItemInput[]): ChartCalculationResult<ParetoPlan> {
  if (!items || items.length === 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '排列图至少需要 1 条有效分类数据。');
  }

  const merged = new Map<string, { display: string; sum: number; firstIndex: number }>();
  let othersSum = 0;
  let hasOthers = false;

  for (let i = 0; i < items.length; i++) {
    const rawVal = items[i].value;
    if (!Number.isFinite(rawVal) || rawVal < 0) {
      return calcFail(
        ErrorCodes.InvalidNumericOrDomainValue,
        `排列图数值列存在非法或负值（第 ${i + 1} 项：${rawVal}），要求全部为非负数。`
      );
    }

    const trimmed = String(items[i].category ?? '').trim() || `分类${i + 1}`;
    const lower = trimmed.toLowerCase();
    if (OTHERS_TOKENS.has(lower)) {
      othersSum += rawVal;
      hasOthers = true;
      continue;
    }

    const existing = merged.get(lower);
    if (existing) {
      existing.sum += rawVal;
    } else {
      merged.set(lower, { display: trimmed, sum: rawVal, firstIndex: i });
    }
  }

  const ordered = Array.from(merged.values()).sort((a, b) => {
    if (b.sum !== a.sum) return b.sum - a.sum;
    return a.firstIndex - b.firstIndex;
  });

  const total = ordered.reduce((acc, x) => acc + x.sum, 0) + (hasOthers ? othersSum : 0);
  if (total <= 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '排列图数值总和为 0，无法计算累计占比。');
  }

  const barItems: ParetoBarItem[] = [];
  let running = 0;
  for (const entry of ordered) {
    running += entry.sum;
    barItems.push({
      category: entry.display,
      value: entry.sum,
      cumulativeRatio: running / total,
      isOthers: false
    });
  }

  if (hasOthers) {
    running += othersSum;
    barItems.push({
      category: '其他',
      value: othersSum,
      cumulativeRatio: running / total,
      isOthers: true
    });
  }

  const roles: SeriesRoleEntry[] = [
    { index: 1, role: 'primary' },
    { index: 2, role: 'accent' },
    { index: 3, role: 'referenceLine' }
  ];

  return calcOk({ total, referenceThreshold: 0.8, items: barItems }, roles);
}
