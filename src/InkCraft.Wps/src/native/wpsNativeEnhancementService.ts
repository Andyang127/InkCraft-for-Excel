import { ErrorCodes } from '../charts/types';
import { extractWpsMetadata } from '../poc2/wpsAuxWriter';
import { captureAndRestoreWpsStyle, globalWpsStyleSnapshotStore } from '../styling/wpsStyleRollbackManager';
import {
  ERROR_BAR_XL_TYPE,
  TRENDLINE_XL_TYPE,
  evaluateBarReverse,
  evaluateErrorBar,
  evaluateTrendline,
  evaluateYAxisZeroing,
  type ErrorBarKind,
  type TrendlineKind
} from './nativeEnhancementRules';

export interface WpsNativeActionResult {
  success: boolean;
  errorCode?: string;
  message: string;
}

export interface WpsTrendlineOrErrorBarRequest {
  mode: 'trendline' | 'errorBar';
  trendlineKind?: TrendlineKind;
  polynomialOrder?: number;
  displayEquation?: boolean;
  displayRSquared?: boolean;
  errorBarKind?: ErrorBarKind;
  errorBarAmount?: number;
}

const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_PRIMARY = 1;
const XL_SECONDARY = 2;
const XL_SCALE_LOG = -4133;
const XL_TICK_LABEL_LOW = -4134;
const XL_ERROR_BAR_DIR_Y = 1;
const XL_ERROR_BAR_BOTH = 1;
const AUX_ROLES = new Set(['transparentSpacer', 'thresholdBand', 'referenceLine', 'labelHelper', 'outlier']);
const LINE_OR_SCATTER_TYPES = new Set([4, 63, 64, 65, 66, 67, -4169, 72, 73, 74, 75]);

function extractNumbers(raw: unknown): number[] {
  const out: number[] = [];
  if (Array.isArray(raw)) {
    for (const item of raw) {
      if (Array.isArray(item)) {
        for (const inner of item) {
          const n = Number(inner);
          if (inner !== null && inner !== '' && typeof inner !== 'boolean' && Number.isFinite(n)) out.push(n);
        }
      } else {
        const n = Number(item);
        if (item !== null && item !== '' && typeof item !== 'boolean' && Number.isFinite(n)) out.push(n);
      }
    }
  } else if (raw !== null && raw !== undefined && raw !== '' && typeof raw !== 'boolean') {
    const n = Number(raw);
    if (Number.isFinite(n)) out.push(n);
  }
  return out;
}

function collectPrimarySeriesValues(ch: any, altText: string): number[] {
  const out: number[] = [];
  const meta = extractWpsMetadata(altText);
  const skipIdx = new Set<number>();
  for (const r of meta?.seriesRoles ?? []) {
    if (r.role === 'transparentSpacer' || r.role === 'labelHelper') skipIdx.add(r.index);
  }
  const count = Number(ch.SeriesCollection?.()?.Count ?? 0);
  for (let i = 1; i <= count; i++) {
    if (skipIdx.has(i)) continue;
    try {
      const s = ch.SeriesCollection(i);
      const grp = Number(s.AxisGroup ?? XL_PRIMARY);
      if (grp !== XL_PRIMARY) continue;
      out.push(...extractNumbers(s.Values));
    } catch { /* ignore */ }
  }
  return out;
}

function findFirstBusinessSeriesIndex(ch: any, altText: string): number {
  const meta = extractWpsMetadata(altText);
  const auxSet = new Set<number>();
  for (const r of meta?.seriesRoles ?? []) {
    if (AUX_ROLES.has(r.role)) auxSet.add(r.index);
  }
  const count = Number(ch.SeriesCollection?.()?.Count ?? 0);
  for (let i = 1; i <= count; i++) {
    if (!auxSet.has(i)) return i;
  }
  return count > 0 ? 1 : 0;
}

function collectChartSeriesValues(ch: any): number[] {
  const out: number[] = [];
  const count = Number(ch.SeriesCollection?.()?.Count ?? 0);
  for (let i = 1; i <= count; i++) {
    try {
      const s = ch.SeriesCollection(i);
      out.push(...extractNumbers(s.Values));
    } catch { /* ignore */ }
  }
  return out;
}

function captureSnapshot(wb: any, sheet: any, chartObj: any): void {
  const { key } = captureAndRestoreWpsStyle.buildKey(wb, sheet, chartObj);
  captureAndRestoreWpsStyle.capture(globalWpsStyleSnapshotStore, key, chartObj, sheet);
}

export function zeroWpsYAxis(
  wb: any,
  sheet: any,
  chartObj: any,
  confirmAllNegative?: () => boolean
): WpsNativeActionResult {
  if (!chartObj?.Chart) {
    return { success: false, errorCode: ErrorCodes.NoSupportedObjectSelected, message: '请先选中一个图表。' };
  }
  const ch = chartObj.Chart;
  const chartType = Number(ch.ChartType ?? 0);
  let isLog = false;
  try { isLog = Number(ch.Axes(XL_VALUE, XL_PRIMARY).ScaleType) === XL_SCALE_LOG; } catch { isLog = false; }
  const values = collectPrimarySeriesValues(ch, String(chartObj?.ShapeRange?.AlternativeText ?? ''));
  const evalRes = evaluateYAxisZeroing(chartType, isLog, values);
  if (!evalRes.allowed) {
    return { success: false, errorCode: evalRes.errorCode, message: evalRes.message };
  }
  if (evalRes.action === 'skipAllZero' || evalRes.action === 'skipMixedSign') {
    return { success: true, message: evalRes.message };
  }
  if (evalRes.action === 'setMaximumZero') {
    if (confirmAllNegative && !confirmAllNegative()) {
      return { success: true, message: '已取消全负值纵轴上限归零操作。' };
    }
    captureSnapshot(wb, sheet, chartObj);
    ch.Axes(XL_VALUE, XL_PRIMARY).MaximumScale = 0;
    return { success: true, message: '已将全负值图表纵轴上限归零（MaximumScale = 0）。' };
  }

  captureSnapshot(wb, sheet, chartObj);
  ch.Axes(XL_VALUE, XL_PRIMARY).MinimumScale = 0;
  return { success: true, message: evalRes.message };
}

export function reverseWpsBarCategories(wb: any, sheet: any, chartObj: any): WpsNativeActionResult {
  if (!chartObj?.Chart) {
    return { success: false, errorCode: ErrorCodes.NoSupportedObjectSelected, message: '请先选中一个 2D 条形图。' };
  }
  const ch = chartObj.Chart;
  const chartType = Number(ch.ChartType ?? 0);
  const values = collectPrimarySeriesValues(ch, String(chartObj?.ShapeRange?.AlternativeText ?? ''));
  const evalRes = evaluateBarReverse(chartType, values);
  if (!evalRes.allowed) {
    return { success: false, errorCode: evalRes.errorCode, message: evalRes.message };
  }

  captureSnapshot(wb, sheet, chartObj);
  const catAxis = ch.Axes(XL_CATEGORY, XL_PRIMARY);
  catAxis.ReversePlotOrder = true;
  // Review Focus #3: NEVER set xlValue.TickLabelPosition = High; move category labels Low (-4134) if negatives exist!
  if (evalRes.setCategoryTickLabelLow) {
    catAxis.TickLabelPosition = XL_TICK_LABEL_LOW;
  }
  return { success: true, message: evalRes.message };
}

export function applyWpsTrendlineOrErrorBar(
  wb: any,
  sheet: any,
  chartObj: any,
  req: WpsTrendlineOrErrorBarRequest
): WpsNativeActionResult {
  if (!chartObj?.Chart) {
    return { success: false, errorCode: ErrorCodes.NoSupportedObjectSelected, message: '请先选中一个图表。' };
  }
  const ch = chartObj.Chart;
  const chartType = Number(ch.ChartType ?? 0);
  const count = Number(ch.SeriesCollection?.()?.Count ?? 0);
  if (count <= 0) {
    return { success: false, errorCode: ErrorCodes.InsufficientSampleOrStat, message: '当前图表不含数据序列。' };
  }

  const targetIdx = findFirstBusinessSeriesIndex(ch, String(chartObj?.ShapeRange?.AlternativeText ?? ''));
  if (targetIdx <= 0) {
    return { success: false, errorCode: ErrorCodes.InsufficientSampleOrStat, message: '当前图表不含有效业务数据序列。' };
  }

  if (req.mode === 'errorBar') {
    const ebEval = evaluateErrorBar(chartType);
    if (!ebEval.allowed) {
      return { success: false, errorCode: ebEval.errorCode, message: ebEval.message };
    }
    captureSnapshot(wb, sheet, chartObj);
    const kind: ErrorBarKind = req.errorBarKind ?? 'stdDev';
    const xlType = ERROR_BAR_XL_TYPE[kind];
    const s = ch.SeriesCollection(targetIdx);
    if (kind === 'stdError') {
      s.ErrorBar(XL_ERROR_BAR_DIR_Y, XL_ERROR_BAR_BOTH, xlType);
    } else {
      s.ErrorBar(XL_ERROR_BAR_DIR_Y, XL_ERROR_BAR_BOTH, xlType, req.errorBarAmount ?? 1);
    }
    return { success: true, message: `已为主序列添加误差线（${kind}）。` };
  }

  const s = ch.SeriesCollection(targetIdx);
  const kind: TrendlineKind = req.trendlineKind ?? 'linear';
  const order = Math.max(2, req.polynomialOrder ?? 2);
  const xVals = extractNumbers(s.XValues);
  const yVals = extractNumbers(s.Values);
  const trEval = evaluateTrendline(chartType, kind, xVals, yVals, order);
  if (!trEval.allowed) {
    return { success: false, errorCode: trEval.errorCode, message: trEval.message };
  }

  captureSnapshot(wb, sheet, chartObj);
  const xlType = TRENDLINE_XL_TYPE[kind];
  const tl = kind === 'polynomial' ? s.Trendlines().Add(xlType, order) : s.Trendlines().Add(xlType);
  try {
    tl.DisplayEquation = req.displayEquation ?? true;
    tl.DisplayRSquared = req.displayRSquared ?? true;
  } catch { /* ignore */ }
  return { success: true, message: `已为主序列添加趋势线（${kind}）。` };
}

export function syncWpsSecondaryAxisColor(wb: any, sheet: any, chartObj: any): WpsNativeActionResult {
  if (!chartObj?.Chart) {
    return { success: false, errorCode: ErrorCodes.NoSupportedObjectSelected, message: '请先选中包含双纵轴的图表。' };
  }
  const ch = chartObj.Chart;
  let hasSecondary = false;
  try {
    if (typeof ch.HasAxis === 'function' && ch.HasAxis(XL_VALUE, XL_SECONDARY)) hasSecondary = true;
  } catch { /* ignore */ }

  const count = Number(ch.SeriesCollection?.()?.Count ?? 0);
  if (!hasSecondary) {
    for (let i = 1; i <= count; i++) {
      try {
        if (Number(ch.SeriesCollection(i).AxisGroup) === XL_SECONDARY) {
          hasSecondary = true;
          break;
        }
      } catch { /* ignore */ }
    }
  }
  if (!hasSecondary) {
    return {
      success: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: '当前图表未启用次坐标轴，无法执行双轴配色同步（IC-E006）。'
    };
  }

  const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
  const auxSet = new Set<number>();
  for (const r of meta?.seriesRoles ?? []) {
    if (AUX_ROLES.has(r.role)) auxSet.add(r.index);
  }

  const findColor = (group: 1 | 2): number | null => {
    for (let i = 1; i <= count; i++) {
      if (auxSet.has(i)) continue;
      try {
        const s = ch.SeriesCollection(i);
        const g = Number(s.AxisGroup ?? 1);
        if (g !== group) continue;
        const st = Number(s.ChartType ?? ch.ChartType ?? 0);
        const preferLine = LINE_OR_SCATTER_TYPES.has(st);
        const lineVis = Number(s?.Format?.Line?.Visible ?? 1) !== 0;
        const fillVis = Number(s?.Format?.Fill?.Visible ?? 1) !== 0;
        const lineRgb = s?.Format?.Line?.ForeColor?.RGB;
        const fillRgb = s?.Format?.Fill?.ForeColor?.RGB;
        if (preferLine) {
          if (lineVis && typeof lineRgb === 'number') return lineRgb;
          if (fillVis && typeof fillRgb === 'number') return fillRgb;
        } else {
          if (fillVis && typeof fillRgb === 'number') return fillRgb;
          if (lineVis && typeof lineRgb === 'number') return lineRgb;
        }
      } catch { /* ignore */ }
    }
    return null;
  };

  const primaryRgb = findColor(XL_PRIMARY);
  const secondaryRgb = findColor(XL_SECONDARY);
  if (primaryRgb === null || secondaryRgb === null) {
    return {
      success: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: '未能从主/次坐标轴的有效业务序列中提取配色（IC-E006）。'
    };
  }

  captureSnapshot(wb, sheet, chartObj);
  const applyAxis = (group: 1 | 2, rgb: number) => {
    const ax = ch.Axes(XL_VALUE, group);
    try { ax.TickLabels.Font.Color = rgb; } catch { /* ignore */ }
    try {
      ax.Format.Line.Visible = -1;
      ax.Format.Line.ForeColor.RGB = rgb;
    } catch { /* ignore */ }
    try {
      if (ax.HasTitle) {
        ax.AxisTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb;
      }
    } catch { /* ignore */ }
  };

  applyAxis(XL_PRIMARY, primaryRgb);
  applyAxis(XL_SECONDARY, secondaryRgb);
  return { success: true, message: '已将主/次纵轴刻度、轴线及标题颜色同步至对应业务序列。' };
}
