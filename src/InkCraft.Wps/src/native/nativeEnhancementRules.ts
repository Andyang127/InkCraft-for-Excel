import { ErrorCodes } from '../charts/types';

export type YAxisZeroAction =
  | 'reject'
  | 'setMinimumZero'
  | 'setMaximumZero'
  | 'skipMixedSign'
  | 'skipAllZero';

export type TrendlineKind =
  | 'linear'
  | 'logarithmic'
  | 'polynomial'
  | 'power'
  | 'exponential'
  | 'movingAvg';

export type ErrorBarKind = 'stdDev' | 'stdError' | 'percent' | 'fixedValue';

export const TRENDLINE_XL_TYPE: Record<TrendlineKind, number> = {
  linear: -4132,
  logarithmic: -4133,
  polynomial: 3,
  power: 4,
  exponential: 5,
  movingAvg: 6
};

export const ERROR_BAR_XL_TYPE: Record<ErrorBarKind, number> = {
  stdDev: -4155,
  stdError: 4,
  percent: 2,
  fixedValue: 1
};

export interface YAxisZeroEvaluation {
  allowed: boolean;
  action: YAxisZeroAction;
  errorCode?: string;
  message: string;
}

export interface BarReverseEvaluation {
  allowed: boolean;
  reversePlotOrder: boolean;
  setCategoryTickLabelLow: boolean;
  errorCode?: string;
  message: string;
}

export interface NativeGuardEvaluation {
  allowed: boolean;
  errorCode?: string;
  message: string;
}

const CHART_TYPES_3D = new Set([
  -4100, -4101, -4102, -4098,
  54, 55, 56, 60, 61, 62, 70, 78, 79,
  83, 84, 85, 86, 87,
  92, 93, 94, 95, 96, 97, 98,
  99, 100, 101, 102, 103, 104, 105,
  106, 107, 108, 109, 110, 111, 112
]);

const STACKED_100_TYPES = new Set([53, 59, 64, 67, 77]);
const ALL_2D_STACKED_TYPES = new Set([52, 53, 58, 59, 63, 64, 66, 67, 76, 77]);
const NO_VALUE_AXIS_TYPES = new Set([5, -4120, 68, 69, 71, 80, 117, 120, 123, 140]);
const RADAR_OR_NON_TREND_TYPES = new Set([-4151, 81, 82, 5, -4120, 68, 69, 71, 80, 117, 118, 119, 120, 121, 122, 123, 140]);
const BAR_2D_TYPES = new Set([57, 58, 59]);

export function evaluateYAxisZeroing(
  chartType: number,
  isLogScale: boolean,
  values: number[]
): YAxisZeroEvaluation {
  if (CHART_TYPES_3D.has(chartType)) {
    return { allowed: false, action: 'reject', errorCode: ErrorCodes.UnsupportedObjectType, message: '3D 图表不支持强制 Y 轴归零（IC-E006）。' };
  }
  if (NO_VALUE_AXIS_TYPES.has(chartType)) {
    return { allowed: false, action: 'reject', errorCode: ErrorCodes.UnsupportedObjectType, message: '当前图表类型不含直角数值 Y 轴，不支持归零（IC-E006）。' };
  }
  if (STACKED_100_TYPES.has(chartType)) {
    return { allowed: false, action: 'reject', errorCode: ErrorCodes.UnsupportedObjectType, message: '百分比堆积图表纵轴固定为 0%–100%，不支持强制归零（IC-E006）。' };
  }
  if (isLogScale) {
    return { allowed: false, action: 'reject', errorCode: ErrorCodes.UnsupportedObjectType, message: '对数坐标轴定义域要求严格大于 0，不能强制从 0 开始（IC-E006）。' };
  }

  let hasAny = false;
  let min = Number.POSITIVE_INFINITY;
  let max = Number.NEGATIVE_INFINITY;
  for (const v of values) {
    if (!Number.isFinite(v)) continue;
    hasAny = true;
    if (v < min) min = v;
    if (v > max) max = v;
  }

  if (!hasAny || (min === 0 && max === 0)) {
    return { allowed: true, action: 'skipAllZero', message: '当前图表数值全为 0 或无有效数值，已跳过归零。' };
  }
  if (min >= 0 && max > 0) {
    return { allowed: true, action: 'setMinimumZero', message: '已将纵轴下限强制归零（MinimumScale = 0）。' };
  }
  if (max <= 0 && min < 0) {
    return { allowed: true, action: 'setMaximumZero', message: '检测到全负值序列，可将纵轴上限归零（MaximumScale = 0）。' };
  }
  return { allowed: true, action: 'skipMixedSign', message: '数据同时包含正负值，0 刻度线已在区间内，已跳过强制归零。' };
}

export function evaluateBarReverse(chartType: number, values: number[]): BarReverseEvaluation {
  if (!BAR_2D_TYPES.has(chartType)) {
    return {
      allowed: false,
      reversePlotOrder: false,
      setCategoryTickLabelLow: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: '「条形图倒序」仅支持 2D 水平条形图（IC-E006）。'
    };
  }
  const hasNegative = values.some((v) => Number.isFinite(v) && v < 0);
  return {
    allowed: true,
    reversePlotOrder: true,
    setCategoryTickLabelLow: hasNegative,
    message: hasNegative
      ? '已将 2D 条形图分类轴倒序，并将分类标签移至低位（Low）以防负值遮挡。'
      : '已将 2D 条形图分类轴倒序（第一名置顶）。'
  };
}

export function evaluateTrendline(
  chartType: number,
  kind: TrendlineKind,
  xValues: number[],
  yValues: number[],
  polynomialOrder = 2
): NativeGuardEvaluation {
  if (CHART_TYPES_3D.has(chartType) || ALL_2D_STACKED_TYPES.has(chartType) || RADAR_OR_NON_TREND_TYPES.has(chartType)) {
    return {
      allowed: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: '3D 图表、堆积图表及非直角图表不支持添加趋势线（IC-E006）。'
    };
  }

  const finiteY = yValues.filter((v) => Number.isFinite(v));
  const minPoints = kind === 'polynomial' ? Math.max(3, polynomialOrder + 1) : 2;
  if (finiteY.length < minPoints) {
    return {
      allowed: false,
      errorCode: ErrorCodes.InsufficientSampleOrStat,
      message: `趋势线拟合至少需要 ${minPoints} 个有效数值点（IC-E011）。`
    };
  }

  const finiteX = xValues.filter((v) => Number.isFinite(v));
  const effX = finiteX.length > 0 ? finiteX : finiteY.map((_, i) => i + 1);

  if (kind === 'logarithmic' || kind === 'power') {
    if (effX.some((x) => x <= 0)) {
      return {
        allowed: false,
        errorCode: ErrorCodes.InsufficientSampleOrStat,
        message: '对数/幂函数趋势线要求所有 X 值严格大于 0（IC-E011）。'
      };
    }
  }
  if (kind === 'exponential' || kind === 'power') {
    if (finiteY.some((y) => y <= 0)) {
      return {
        allowed: false,
        errorCode: ErrorCodes.InsufficientSampleOrStat,
        message: '指数/幂函数趋势线要求所有 Y 值严格大于 0（IC-E011）。'
      };
    }
  }
  return { allowed: true, message: '趋势线校验通过。' };
}

export function evaluateErrorBar(chartType: number): NativeGuardEvaluation {
  if (CHART_TYPES_3D.has(chartType) || RADAR_OR_NON_TREND_TYPES.has(chartType)) {
    return {
      allowed: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: '3D 图表及饼图/雷达图等类型不支持添加误差线（IC-E006）。'
    };
  }
  return { allowed: true, message: '误差线校验通过。' };
}
