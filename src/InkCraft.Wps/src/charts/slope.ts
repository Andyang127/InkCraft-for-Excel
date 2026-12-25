import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type SeriesRoleEntry } from './types';

export interface SlopeItemInput {
  name: string;
  startValue: number;
  endValue: number;
}

export interface SlopeItemRow {
  name: string;
  startValue: number;
  endValue: number;
  delta: number;
  direction: 'up' | 'down' | 'flat';
  percentChange: number | null;
}

export interface SlopePlan {
  minValue: number;
  maxValue: number;
  hasSemanticColors: boolean;
  items: SlopeItemRow[];
}

const FLAT_EPSILON = 1e-12;

export function calculateSlope(items: SlopeItemInput[]): ChartCalculationResult<SlopePlan> {
  if (!items || items.length === 0) {
    return calcFail(
      ErrorCodes.InsufficientSampleOrStat,
      '坡度图至少需要 1 项有效对比数据（类别 + 期初值 + 期末值）。'
    );
  }

  let minV = Number.POSITIVE_INFINITY;
  let maxV = Number.NEGATIVE_INFINITY;
  const rows: SlopeItemRow[] = [];
  const roles: SeriesRoleEntry[] = [];

  for (let i = 0; i < items.length; i++) {
    const start = items[i].startValue;
    const end = items[i].endValue;
    if (!Number.isFinite(start) || !Number.isFinite(end)) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `坡度图第 ${i + 1} 项包含非法数值。`);
    }

    if (start < minV) minV = start;
    if (end < minV) minV = end;
    if (start > maxV) maxV = start;
    if (end > maxV) maxV = end;

    let delta = end - start;
    let direction: 'up' | 'down' | 'flat';
    let role: SeriesRoleEntry['role'];
    if (Math.abs(delta) <= FLAT_EPSILON) {
      delta = 0;
      direction = 'flat';
      role = 'referenceLine';
    } else if (delta > 0) {
      direction = 'up';
      role = 'primary';
    } else {
      direction = 'down';
      role = 'accent';
    }

    const percentChange = Math.abs(start) > FLAT_EPSILON ? delta / Math.abs(start) : null;
    rows.push({
      name: String(items[i].name ?? '').trim() || `项目${i + 1}`,
      startValue: start,
      endValue: end,
      delta,
      direction,
      percentChange
    });
    roles.push({ index: i + 1, role });
  }

  return calcOk({ minValue: minV, maxValue: maxV, hasSemanticColors: true, items: rows }, roles);
}
