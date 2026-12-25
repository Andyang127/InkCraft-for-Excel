import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult } from './types';

export interface BulletItemInput {
  name: string;
  actual: number;
  target: number;
  poor: number;
  medium: number;
  good: number;
}

export interface BulletRowPlan {
  name: string;
  actual: number;
  target: number;
  band1Width: number;
  band2Width: number;
  band3Width: number;
}

export interface BulletPlan {
  axisMax: number;
  rows: BulletRowPlan[];
}

export function calculateBullet(items: BulletItemInput[]): ChartCalculationResult<BulletPlan> {
  if (!items || items.length === 0 || items.length > 20) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '子弹图需要 1 至 20 行有效 KPI 数据。');
  }

  const rows: BulletRowPlan[] = [];
  let axisMax = 0;

  for (const item of items) {
    if (
      !Number.isFinite(item.actual) ||
      !Number.isFinite(item.target) ||
      !Number.isFinite(item.poor) ||
      !Number.isFinite(item.medium) ||
      !Number.isFinite(item.good)
    ) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `KPI「${item.name}」含非法数值。`);
    }
    if (item.poor < 0 || item.medium <= item.poor || item.good <= item.medium || item.actual < 0 || item.target < 0) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `KPI「${item.name}」阈值必须非负且严格递增。`);
    }

    rows.push({
      name: item.name,
      actual: item.actual,
      target: item.target,
      band1Width: item.poor,
      band2Width: item.medium - item.poor,
      band3Width: item.good - item.medium
    });
    axisMax = Math.max(axisMax, item.good, item.actual, item.target);
  }

  return calcOk(
    { axisMax, rows },
    [
      { index: 1, role: 'thresholdBand' },
      { index: 2, role: 'thresholdBand' },
      { index: 3, role: 'thresholdBand' },
      { index: 4, role: 'primary' },
      { index: 5, role: 'referenceLine' }
    ]
  );
}
