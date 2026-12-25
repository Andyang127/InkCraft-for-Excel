import {
  calcFail,
  calcOk,
  ErrorCodes,
  type ChartCalculationResult,
  type ChartWarning,
  type SeriesRoleEntry
} from './types';

export type SpcMode = 'IMR' | 'ThreeSigma';

export interface SpcOptions {
  mode?: SpcMode;
  clampLclToZero?: boolean;
  includeMrChart?: boolean;
}

export interface SpcPointInput {
  label: string;
  value: number | null;
}

export interface SpcComputedPoint {
  label: string;
  value: number;
  movingRange: number | null;
  isOutlier: boolean;
  isMrOutlier: boolean;
}

export interface SpcPlan {
  mode: SpcMode;
  includeMrChart: boolean;
  cl: number;
  ucl: number;
  lcl: number;
  mrBar: number;
  uclMr: number;
  lclMr: number;
  sampleStdDev: number;
  points: SpcComputedPoint[];
  outlierIndices: number[];
  mrOutlierIndices: number[];
}

export const SPC_CONSTANT_E2 = 2.66;
export const SPC_CONSTANT_D3 = 0.0;
export const SPC_CONSTANT_D4 = 3.267;
export const SPC_CONSTANT_D2 = 1.128;

export function calculateSpc(
  rawPoints: SpcPointInput[],
  options: SpcOptions = {}
): ChartCalculationResult<SpcPlan> {
  const mode: SpcMode = options.mode ?? 'IMR';
  const clampLclToZero = options.clampLclToZero ?? false;
  const includeMrChart = (options.includeMrChart ?? false) && mode === 'IMR';

  if (!rawPoints || rawPoints.length === 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '控制图至少需要 2 个有效实测样本。');
  }

  const valid: Array<{ label: string; value: number }> = [];
  for (let i = 0; i < rawPoints.length; i++) {
    const pt = rawPoints[i];
    if (pt.value === null || pt.value === undefined) continue;
    if (!Number.isFinite(pt.value)) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `控制图第 ${i + 1} 个样本含非法数值。`);
    }
    const label = String(pt.label ?? '').trim() || String(valid.length + 1);
    valid.push({ label, value: pt.value });
  }

  if (valid.length < 2) {
    return calcFail(
      ErrorCodes.InsufficientSampleOrStat,
      `控制图有效样本量不足（仅 ${valid.length} 个，至少需要 2 个）。`
    );
  }

  const firstVal = valid[0].value;
  const allEqual = valid.every((p) => p.value === firstVal);
  const cl = allEqual ? firstVal : valid.reduce((acc, p) => acc + p.value, 0) / valid.length;
  const mrs: Array<number | null> = new Array(valid.length).fill(null);
  let mrSum = 0;
  for (let i = 1; i < valid.length; i++) {
    const mr = Math.abs(valid[i].value - valid[i - 1].value);
    mrs[i] = mr;
    mrSum += mr;
  }
  const mrBar = allEqual ? 0 : mrSum / (valid.length - 1);

  let sqSum = 0;
  for (let i = 0; i < valid.length; i++) {
    const d = valid[i].value - cl;
    sqSum += d * d;
  }
  const sampleStdDev = allEqual ? 0 : Math.sqrt(sqSum / (valid.length - 1));

  let ucl: number;
  let lcl: number;
  let zeroVariance = false;
  const warnings: ChartWarning[] = [];
  if (mode === 'IMR') {
    zeroVariance = allEqual || mrBar === 0;
    ucl = zeroVariance ? cl : cl + SPC_CONSTANT_E2 * mrBar;
    lcl = zeroVariance ? cl : cl - SPC_CONSTANT_E2 * mrBar;
    if (zeroVariance) {
      warnings.push({
        code: ErrorCodes.BoundaryDegradationWarning,
        message: '数据无变异（MR̄ = 0），控制限已退化为与中心线重合。'
      });
    }
  } else {
    zeroVariance = allEqual || sampleStdDev === 0;
    ucl = zeroVariance ? cl : cl + 3 * sampleStdDev;
    lcl = zeroVariance ? cl : cl - 3 * sampleStdDev;
    if (zeroVariance) {
      warnings.push({
        code: ErrorCodes.BoundaryDegradationWarning,
        message: '数据无变异（样本标准差 s = 0），控制限已退化为与中心线重合。'
      });
    }
  }

  if (clampLclToZero && lcl < 0) lcl = 0;

  const uclMr = SPC_CONSTANT_D4 * mrBar;
  const lclMr = SPC_CONSTANT_D3 * mrBar;

  const points: SpcComputedPoint[] = [];
  const outlierIndices: number[] = [];
  const mrOutlierIndices: number[] = [];

  for (let i = 0; i < valid.length; i++) {
    const val = valid[i].value;
    const isOutlier = !zeroVariance && (val > ucl || val < lcl);
    const mr = mrs[i];
    const isMrOutlier = !zeroVariance && mr !== null && mr > uclMr;
    if (isOutlier) outlierIndices.push(i);
    if (isMrOutlier) mrOutlierIndices.push(i);
    points.push({
      label: valid[i].label,
      value: val,
      movingRange: mr,
      isOutlier,
      isMrOutlier
    });
  }

  const roles: SeriesRoleEntry[] = [
    { index: 1, role: 'primary' },
    { index: 2, role: 'referenceLine' },
    { index: 3, role: 'referenceLine' },
    { index: 4, role: 'referenceLine' },
    { index: 5, role: 'outlier' }
  ];

  return calcOk(
    { mode, includeMrChart, cl, ucl, lcl, mrBar, uclMr, lclMr, sampleStdDev, points, outlierIndices, mrOutlierIndices },
    roles,
    warnings
  );
}
