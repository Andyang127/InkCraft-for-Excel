import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type SeriesRoleEntry } from './types';

export type StepMode = 'step-after' | 'step-before';

export interface StepPointInput {
  x: number;
  y: number;
}

export interface StepOptions {
  mode?: StepMode;
}

export interface StepPlan {
  mode: StepMode;
  minX: number;
  maxX: number;
  minY: number;
  maxY: number;
  expandedPoints: StepPointInput[];
}

export function calculateStep(
  points: StepPointInput[],
  options?: StepOptions
): ChartCalculationResult<StepPlan> {
  if (!points || points.length < 2) {
    return calcFail(
      ErrorCodes.InsufficientSampleOrStat,
      '阶梯图至少需要 2 个有效坐标点（有序 X + 阶梯数值 Y）。'
    );
  }

  const mode: StepMode = options?.mode === 'step-before' ? 'step-before' : 'step-after';
  let minX = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;

  for (let i = 0; i < points.length; i++) {
    const { x, y } = points[i];
    if (!Number.isFinite(x) || !Number.isFinite(y)) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `阶梯图第 ${i + 1} 个坐标点包含非法数值。`);
    }
    if (x < minX) minX = x;
    if (x > maxX) maxX = x;
    if (y < minY) minY = y;
    if (y > maxY) maxY = y;
  }

  const expandedPoints: StepPointInput[] = [{ x: points[0].x, y: points[0].y }];
  for (let i = 1; i < points.length; i++) {
    const prev = points[i - 1];
    const curr = points[i];
    if (mode === 'step-before') {
      expandedPoints.push({ x: prev.x, y: curr.y });
    } else {
      expandedPoints.push({ x: curr.x, y: prev.y });
    }
    expandedPoints.push({ x: curr.x, y: curr.y });
  }

  const roles: SeriesRoleEntry[] = [{ index: 1, role: 'primary' }];
  return calcOk({ mode, minX, maxX, minY, maxY, expandedPoints }, roles);
}
