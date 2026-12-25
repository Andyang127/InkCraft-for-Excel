import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type SeriesRoleEntry } from './types';

export interface DumbbellItemInput {
  name: string;
  preValue: number;
  postValue: number;
}

export interface DumbbellItemRow {
  name: string;
  yPosition: number;
  preValue: number;
  postValue: number;
  positiveDelta: number;
  negativeDelta: number;
}

export interface DumbbellPlan {
  minValue: number;
  maxValue: number;
  labelAnchorX: number;
  items: DumbbellItemRow[];
}

export function calculateDumbbell(items: DumbbellItemInput[]): ChartCalculationResult<DumbbellPlan> {
  if (!items || items.length === 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '哑铃图至少需要 1 项有效对比数据。');
  }

  let minV = Number.POSITIVE_INFINITY;
  let maxV = Number.NEGATIVE_INFINITY;
  for (let i = 0; i < items.length; i++) {
    const { preValue, postValue } = items[i];
    if (!Number.isFinite(preValue) || !Number.isFinite(postValue)) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `哑铃图第 ${i + 1} 项包含非法数值。`);
    }
    if (preValue < minV) minV = preValue;
    if (postValue < minV) minV = postValue;
    if (preValue > maxV) maxV = preValue;
    if (postValue > maxV) maxV = postValue;
  }

  const span = maxV - minV;
  const pad = span > 0 ? Math.max(span * 0.12, 1) : Math.max(Math.abs(minV) * 0.1, 1);
  const rows: DumbbellItemRow[] = items.map((item, i) => ({
    name: String(item.name ?? '').trim() || `项目${i + 1}`,
    yPosition: items.length - i,
    preValue: item.preValue,
    postValue: item.postValue,
    positiveDelta: Math.max(0, item.postValue - item.preValue),
    negativeDelta: Math.max(0, item.preValue - item.postValue)
  }));

  const roles: SeriesRoleEntry[] = [
    { index: 1, role: 'primary' },
    { index: 2, role: 'accent' },
    { index: 3, role: 'labelHelper' }
  ];

  return calcOk({ minValue: minV, maxValue: maxV, labelAnchorX: minV - pad, items: rows }, roles);
}
