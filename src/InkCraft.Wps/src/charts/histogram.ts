import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type ChartWarning } from './types';

export type HistogramBinMode = 'autoScott' | 'binWidth' | 'binCount';

export interface HistogramOptions {
  mode?: HistogramBinMode;
  binWidth?: number;
  binCount?: number;
  sourceRangeRef?: string;
}

export interface HistogramBin {
  lower: number;
  upper: number;
  lowerInclusive: boolean;
  count: number;
  label: string;
  countIfsFormula: string;
}

export interface HistogramPlan {
  min: number;
  max: number;
  mean: number;
  sampleStdDev: number;
  binWidth: number;
  bins: HistogramBin[];
}

function fmtNum(v: number): string {
  return Number.isInteger(v) ? String(v) : v.toPrecision(15).replace(/\.?0+$/, '');
}

function computeLabelDecimals(binWidth: number): number {
  if (!Number.isFinite(binWidth) || binWidth <= 0) return 2;
  const needed = Math.ceil(-Math.log10(binWidth)) + 1;
  return Math.max(2, Math.min(6, needed));
}

function fmtLabel(v: number, decimals = 2): string {
  const factor = Math.pow(10, decimals);
  return String(Math.round(v * factor) / factor);
}

export function calculateHistogram(
  values: number[],
  options: HistogramOptions = {}
): ChartCalculationResult<HistogramPlan> {
  const mode: HistogramBinMode = options.mode ?? 'autoScott';
  const srcRef = options.sourceRangeRef && options.sourceRangeRef.trim() ? options.sourceRangeRef : '$A$2:$A$100';

  if (!values || values.length < 2) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '直方图至少需要 2 个有效数值样本（n >= 2）。');
  }

  for (const v of values) {
    if (!Number.isFinite(v)) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, '直方图数据包含非有限数值。');
    }
  }

  const MAX_BINS = 1000;
  if (mode === 'binWidth') {
    if (options.binWidth === undefined || !Number.isFinite(options.binWidth) || options.binWidth <= 0) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, '手动箱宽必须为大于 0 的有限数值。');
    }
  } else if (mode === 'binCount') {
    if (options.binCount === undefined || !Number.isInteger(options.binCount) || options.binCount < 1 || options.binCount > MAX_BINS) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `手动箱数必须为 1 至 ${MAX_BINS} 之间的整数。`);
    }
  }

  const n = values.length;
  const min = Math.min(...values);
  const max = Math.max(...values);
  const mean = values.reduce((a, b) => a + b, 0) / n;
  const sumSq = values.reduce((acc, v) => acc + (v - mean) * (v - mean), 0);
  const stdDev = Math.sqrt(sumSq / (n - 1));
  const range = max - min;
  const warnings: ChartWarning[] = [];
  const roles = [{ index: 1, role: 'primary' as const }];

  if (range === 0 || stdDev === 0) {
    warnings.push({
      code: ErrorCodes.BoundaryDegradationWarning,
      message: '数据无变异（极差为 0），已自动合并为单箱。'
    });
    const fVal = fmtNum(min);
    return calcOk(
      {
        min,
        max,
        mean,
        sampleStdDev: stdDev,
        binWidth: 0,
        bins: [
          {
            lower: min,
            upper: max,
            lowerInclusive: true,
            count: n,
            label: `[${fmtLabel(min)}, ${fmtLabel(max)}]`,
            countIfsFormula: `=COUNTIFS(${srcRef},">=${fVal}",${srcRef},"<=${fVal}")`
          }
        ]
      },
      roles,
      warnings
    );
  }

  let binWidth: number;
  let binCount: number;

  if (mode === 'binWidth') {
    binWidth = options.binWidth!;
    const rawCount = Math.ceil(range / binWidth);
    if (!Number.isFinite(rawCount) || rawCount > MAX_BINS) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `按当前箱宽计算的分箱数量超过上限（${MAX_BINS} 箱），请增大箱宽。`);
    }
    binCount = Math.max(1, rawCount);
  } else if (mode === 'binCount') {
    binCount = options.binCount!;
    binWidth = range / binCount;
  } else {
    if (n < 5) {
      binCount = Math.min(5, n);
      binWidth = range / binCount;
      warnings.push({
        code: ErrorCodes.BoundaryDegradationWarning,
        message: `样本量偏少（n=${n} < 5），已回退为 ${binCount} 个等宽箱。`
      });
    } else {
      binWidth = (3.49 * stdDev) / Math.pow(n, 1 / 3);
      const rawAutoCount = Math.ceil(range / binWidth);
      if (!Number.isFinite(rawAutoCount) || rawAutoCount > MAX_BINS) {
        binCount = MAX_BINS;
        binWidth = range / binCount;
        warnings.push({
          code: ErrorCodes.BoundaryDegradationWarning,
          message: `自动分箱数超过上限，已钳位至 ${MAX_BINS} 箱。`
        });
      } else {
        binCount = Math.max(1, rawAutoCount);
      }
    }
  }

  const labelDecimals = computeLabelDecimals(binWidth);
  const eps = 1e-12 * Math.max(1, Math.abs(max));
  const bins: HistogramBin[] = [];

  for (let i = 0; i < binCount; i++) {
    const lower = min + i * binWidth;
    const upper = i === binCount - 1 && mode === 'binCount' ? max : min + (i + 1) * binWidth;
    const effectiveUpper = i === binCount - 1 ? Math.max(upper, max) + eps : upper;
    const isFirst = i === 0;

    let count = 0;
    for (const v of values) {
      const passLower = isFirst ? v >= lower - eps : v > lower;
      const passUpper = v <= effectiveUpper;
      if (passLower && passUpper) count++;
    }

    const fLower = fmtNum(lower);
    const fUpper = fmtNum(i === binCount - 1 ? Math.max(upper, max) + eps : upper);
    const lowerOp = isFirst ? '>=' : '>';

    bins.push({
      lower,
      upper,
      lowerInclusive: isFirst,
      count,
      label: `${isFirst ? '[' : '('}${fmtLabel(lower, labelDecimals)}, ${fmtLabel(upper, labelDecimals)}]`,
      countIfsFormula: `=COUNTIFS(${srcRef},"${lowerOp}${fLower}",${srcRef},"<=${fUpper}")`
    });
  }

  return calcOk({ min, max, mean, sampleStdDev: stdDev, binWidth, bins }, roles, warnings);
}
