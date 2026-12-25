import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type ChartWarning, type SeriesRoleEntry } from './types';

export type QuartileMode = 'INC' | 'EXC';

export interface BoxplotGroupInput {
  name: string;
  values: number[];
}

export interface BoxplotOptions {
  quartileMode?: QuartileMode;
}

export interface BoxplotGroupSummary {
  name: string;
  q1: number;
  median: number;
  q3: number;
  mean: number;
  iqr: number;
  whiskerLow: number;
  whiskerHigh: number;
  baseSpacer: number;
  lowerBoxHeight: number;
  upperBoxHeight: number;
  lowerWhiskerError: number;
  upperWhiskerError: number;
  outliers: number[];
}

export interface BoxplotPlan {
  quartileMode: QuartileMode;
  baselineOffset: number;
  groups: BoxplotGroupSummary[];
}

function computeQuartile(sorted: number[], p: number, mode: QuartileMode): number {
  const n = sorted.length;
  const pos = mode === 'EXC' ? p * (n + 1) - 1 : p * (n - 1);
  const lo = Math.floor(pos);
  const hi = Math.ceil(pos);
  const frac = pos - lo;
  return sorted[lo] + frac * (sorted[hi] - sorted[lo]);
}

export function calculateBoxplot(
  groups: BoxplotGroupInput[],
  options: BoxplotOptions = {}
): ChartCalculationResult<BoxplotPlan> {
  const mode: QuartileMode = options.quartileMode ?? 'INC';
  if (!groups || groups.length === 0) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '箱形图至少需要 1 个有效数据分组。');
  }

  const minRequired = mode === 'EXC' ? 3 : 2;
  const summaries: BoxplotGroupSummary[] = [];

  for (const g of groups) {
    if (!g.values || g.values.length < minRequired) {
      return calcFail(
        ErrorCodes.InsufficientSampleOrStat,
        `分组「${g.name}」样本量不足，QUARTILE.${mode} 要求至少 ${minRequired} 个有效数值。`
      );
    }

    for (const v of g.values) {
      if (!Number.isFinite(v)) {
        return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `分组「${g.name}」包含非有限数值。`);
      }
    }

    const sorted = [...g.values].sort((a, b) => a - b);
    const q1 = computeQuartile(sorted, 0.25, mode);
    const median = computeQuartile(sorted, 0.5, mode);
    const q3 = computeQuartile(sorted, 0.75, mode);
    const iqr = q3 - q1;
    const lowFence = q1 - 1.5 * iqr;
    const highFence = q3 + 1.5 * iqr;

    const outliers: number[] = [];
    let whiskerLow: number | null = null;
    let whiskerHigh: number | null = null;

    for (const v of sorted) {
      if (v < lowFence || v > highFence) {
        outliers.push(v);
      } else {
        if (whiskerLow === null) whiskerLow = v;
        whiskerHigh = v;
      }
    }

    const wl = whiskerLow ?? q1;
    const wh = whiskerHigh ?? q3;
    const mean = sorted.reduce((a, b) => a + b, 0) / sorted.length;

    summaries.push({
      name: g.name,
      q1,
      median,
      q3,
      mean,
      iqr,
      whiskerLow: wl,
      whiskerHigh: wh,
      baseSpacer: q1,
      lowerBoxHeight: median - q1,
      upperBoxHeight: q3 - median,
      lowerWhiskerError: q1 - wl,
      upperWhiskerError: wh - q3,
      outliers
    });
  }

  const warnings: ChartWarning[] = [];
  const hasOutliers = summaries.some((g) => g.outliers.length > 0);
  const minQ1 = Math.min(...summaries.map((g) => g.q1));
  const minWhisker = Math.min(...summaries.map((g) => g.whiskerLow));
  let baselineOffset = 0;
  if (minQ1 < 0) {
    baselineOffset = Math.floor(Math.min(minQ1, minWhisker) - 1);
    warnings.push({
      code: ErrorCodes.BoundaryDegradationWarning,
      message: `存在负值下四分位数（Q1 < 0），已自动启用统一基线偏移（BaselineOffset = ${baselineOffset}）确保箱体对齐不跨 0 轴错位。`
    });
  }
  for (const g of summaries) {
    g.baseSpacer = g.q1 - baselineOffset;
  }

  const roles: SeriesRoleEntry[] = [
    { index: 1, role: 'transparentSpacer' },
    { index: 2, role: 'primary' },
    { index: 3, role: 'primary' },
    { index: 4, role: 'accent' }
  ];
  if (hasOutliers) {
    roles.push({ index: 5, role: 'outlier' });
  }

  return calcOk({ quartileMode: mode, baselineOffset, groups: summaries }, roles, warnings);
}
