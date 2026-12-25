import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type SeriesRoleEntry } from './types';

export interface TornadoItemInput {
  category: string;
  leftValue: number;
  rightValue: number;
}

export interface TornadoItemRow {
  category: string;
  leftNegated: number;
  rightValue: number;
}

export interface TornadoPlan {
  maxAbsValue: number;
  axisNumberFormat: string;
  items: TornadoItemRow[];
}

export function calculateTornado(items: TornadoItemInput[]): ChartCalculationResult<TornadoPlan> {
  if (!items || items.length === 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '旋风图至少需要 1 项有效分类数据。');
  }

  let maxAbs = 0;
  const rows: TornadoItemRow[] = [];
  for (let i = 0; i < items.length; i++) {
    const { leftValue, rightValue } = items[i];
    if (!Number.isFinite(leftValue) || leftValue < 0 || !Number.isFinite(rightValue) || rightValue < 0) {
      return calcFail(
        ErrorCodes.InvalidNumericOrDomainValue,
        `旋风图第 ${i + 1} 项含非法或负值，左右两侧均须为非负数。`
      );
    }
    if (leftValue > maxAbs) maxAbs = leftValue;
    if (rightValue > maxAbs) maxAbs = rightValue;
    rows.push({
      category: String(items[i].category ?? '').trim() || `分类${i + 1}`,
      leftNegated: leftValue === 0 ? 0 : -leftValue,
      rightValue
    });
  }

  if (maxAbs <= 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '旋风图所有数值均为 0，无法绘制对比条形。');
  }

  const roles: SeriesRoleEntry[] = [
    { index: 1, role: 'primary' },
    { index: 2, role: 'accent' }
  ];

  return calcOk({ maxAbsValue: maxAbs, axisNumberFormat: '0;0;0', items: rows }, roles);
}
