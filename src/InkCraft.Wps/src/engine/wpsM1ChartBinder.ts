import { calculateDumbbell, type DumbbellPlan } from '../charts/dumbbell';
import { calculateGantt, type GanttPlan } from '../charts/gantt';
import { calculateLollipop, type LollipopPlan } from '../charts/lollipop';
import { calculatePareto, type ParetoPlan } from '../charts/pareto';
import { calculateQuadrant, type QuadrantPlan } from '../charts/quadrant';
import { calculateSpc, type SpcPlan } from '../charts/spc';
import { calculateTornado, type TornadoPlan } from '../charts/tornado';
import { ErrorCodes, type SeriesRoleEntry } from '../charts/types';
import type { SanitizedTableResult } from '../data/dataSanitizer';
import type { WpsAuxPlacement } from '../poc2/wpsAuxWriter';
import { getTheme } from '../styling/themeRegistry';
import { applyWpsChartBaseStyle, styleWpsAxis, styleWpsDataLabels } from '../styling/wpsChartThemeStyler';

export interface M1WpsBuildOptions {
  spcMode?: 'IMR' | 'ThreeSigma';
  clampLclToZero?: boolean;
  includeMrChart?: boolean;
  quadrantCrosshairMode?: 'mean' | 'median';
}

export interface M1WpsBuiltPayload {
  matrix: unknown[][];
  roles: SeriesRoleEntry[];
  refreshMode: 'liveFormula' | 'staticSnapshot';
  paretoPlan?: ParetoPlan;
  spcPlan?: SpcPlan;
  ganttPlan?: GanttPlan;
  dumbbellPlan?: DumbbellPlan;
  tornadoPlan?: TornadoPlan;
  quadrantPlan?: QuadrantPlan;
  lollipopPlan?: LollipopPlan;
  calcWarnings: string[];
}

const M1_TYPES = new Set(['pareto', 'spc', 'gantt', 'dumbbell', 'tornado', 'quadrant', 'lollipop']);
const XL_COLUMN_CLUSTERED = 51;
const XL_BAR_CLUSTERED = 57;
const XL_BAR_STACKED = 58;
const XL_LINE = 4;
const XL_LINE_MARKERS = 65;
const XL_XY_SCATTER = -4169;
const XL_XY_SCATTER_LINES_NO_MARKERS = 75;
const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_PRIMARY = 1;
const XL_SECONDARY = 2;
const XL_TICK_LABEL_LOW = -4134;
const XL_TICK_LABEL_NONE = -4142;
const XL_ERROR_BAR_X = -4168;
const XL_ERROR_BAR_Y = 1;
const XL_ERROR_BAR_BOTH = 1;
const XL_ERROR_BAR_CUSTOM = -4114;
const XL_NO_CAP = 2;
const XL_MARKER_NONE = -4142;
const XL_MARKER_CIRCLE = 8;
const MSO_LINE_DASH = 4;

export function isM1WpsChartType(chartType: string): boolean {
  return M1_TYPES.has(chartType.toLowerCase());
}

export function getM1MinCols(chartType: string): number {
  const t = chartType.toLowerCase();
  if (t === 'gantt' || t === 'dumbbell' || t === 'tornado' || t === 'quadrant') return 3;
  if (t === 'spc') return 1;
  return 2;
}

export function getM1NumericCols(chartType: string, totalCols: number): number[] {
  const t = chartType.toLowerCase();
  if (t === 'gantt' || t === 'dumbbell' || t === 'tornado' || t === 'quadrant') {
    return totalCols >= 3 ? [1, 2] : [1];
  }
  if (t === 'spc') return totalCols >= 2 ? [1] : [0];
  return totalCols >= 2 ? [1] : [0];
}

export function buildM1WpsPayload(
  chartType: string,
  sanitized: SanitizedTableResult,
  options: M1WpsBuildOptions = {}
): M1WpsBuiltPayload {
  switch (chartType.toLowerCase()) {
    case 'pareto': {
      const res = calculatePareto(
        sanitized.cleanRows.map((r) => ({ category: String(r[0] ?? ''), value: Number(r[1]) }))
      );
      if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage}`);
      const p = res.value;
      const matrix: unknown[][] = [
        ['分类', '数值', '累计占比', '80%基准线'],
        ...p.items.map((it) => [it.category, it.value, it.cumulativeRatio, p.referenceThreshold])
      ];
      return { matrix, roles: res.seriesRoles, refreshMode: 'staticSnapshot', paretoPlan: p, calcWarnings: [] };
    }

    case 'spc': {
      const hasLabel = sanitized.headers.length >= 2;
      const res = calculateSpc(
        sanitized.cleanRows.map((r, i) => ({
          label: hasLabel ? String(r[0] ?? i + 1) : String(i + 1),
          value: Number(hasLabel ? r[1] : r[0])
        })),
        { mode: options.spcMode ?? 'IMR', clampLclToZero: options.clampLclToZero, includeMrChart: options.includeMrChart }
      );
      if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InsufficientSampleOrStat}] ${res.errorMessage}`);
      const p = res.value;
      const matrix: unknown[][] = [
        ['序号', '观测值', 'UCL', 'CL', 'LCL', '越界点', '移动极差MR', 'UCL_MR', 'CL_MR', 'MR越界'],
        ...p.points.map((pt) => [
          pt.label,
          pt.value,
          p.ucl,
          p.cl,
          p.lcl,
          pt.isOutlier ? pt.value : null,
          pt.movingRange ?? null,
          p.uclMr,
          p.mrBar,
          pt.isMrOutlier && pt.movingRange !== null ? pt.movingRange : null
        ])
      ];
      return {
        matrix,
        roles: res.seriesRoles,
        refreshMode: 'staticSnapshot',
        spcPlan: p,
        calcWarnings: res.warnings.map((w) => w.message)
      };
    }

    case 'gantt': {
      const res = calculateGantt(
        sanitized.cleanRows.map((r) => ({
          name: String(r[0] ?? ''),
          startSerial: Number(r[1]),
          durationDays: Number(r[2])
        }))
      );
      if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage}`);
      const p = res.value;
      const matrix: unknown[][] = [
        ['任务', '起始占位', '工期(天)'],
        ...p.tasks.map((t) => [t.name, t.startSerial, t.durationDays])
      ];
      return { matrix, roles: res.seriesRoles, refreshMode: 'staticSnapshot', ganttPlan: p, calcWarnings: [] };
    }

    case 'dumbbell': {
      const res = calculateDumbbell(
        sanitized.cleanRows.map((r) => ({
          name: String(r[0] ?? ''),
          preValue: Number(r[1]),
          postValue: Number(r[2])
        }))
      );
      if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage}`);
      const p = res.value;
      const matrix: unknown[][] = [
        ['项目', 'Y位置', '前期值', '后期值', '正向差值', '负向差值', '标签X锚点'],
        ...p.items.map((it) => [it.name, it.yPosition, it.preValue, it.postValue, it.positiveDelta, it.negativeDelta, p.labelAnchorX])
      ];
      return { matrix, roles: res.seriesRoles, refreshMode: 'liveFormula', dumbbellPlan: p, calcWarnings: [] };
    }

    case 'tornado': {
      const res = calculateTornado(
        sanitized.cleanRows.map((r) => ({
          category: String(r[0] ?? ''),
          leftValue: Number(r[1]),
          rightValue: Number(r[2])
        }))
      );
      if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage}`);
      const p = res.value;
      const matrix: unknown[][] = [
        [sanitized.headers[0] ?? '分类', sanitized.headers[1] ?? '左侧', sanitized.headers[2] ?? '右侧'],
        ...p.items.map((it) => [it.category, it.leftNegated, it.rightValue])
      ];
      return { matrix, roles: res.seriesRoles, refreshMode: 'staticSnapshot', tornadoPlan: p, calcWarnings: [] };
    }

    case 'quadrant': {
      const res = calculateQuadrant(
        sanitized.cleanRows.map((r) => ({
          label: String(r[0] ?? ''),
          x: Number(r[1]),
          y: Number(r[2])
        })),
        { crosshairMode: options.quadrantCrosshairMode ?? 'mean' }
      );
      if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage}`);
      const p = res.value;
      const matrix: unknown[][] = [
        ['名称', sanitized.headers[1] ?? 'X', sanitized.headers[2] ?? 'Y', '象限'],
        ...p.points.map((pt) => [pt.label, pt.x, pt.y, `Q${pt.quadrant}`])
      ];
      return { matrix, roles: res.seriesRoles, refreshMode: 'staticSnapshot', quadrantPlan: p, calcWarnings: [] };
    }

    case 'lollipop': {
      const res = calculateLollipop(
        sanitized.cleanRows.map((r) => ({
          category: String(r[0] ?? ''),
          value: Number(r[1])
        }))
      );
      if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage}`);
      const p = res.value;
      const matrix: unknown[][] = [
        ['分类', '序号X', '数值', '下杆误差', '上杆误差', '标签Y锚点'],
        ...p.items.map((it) => [it.category, it.xIndex, it.value, it.minusStemError, it.plusStemError, 0])
      ];
      return { matrix, roles: res.seriesRoles, refreshMode: 'staticSnapshot', lollipopPlan: p, calcWarnings: [] };
    }

    default:
      throw new Error(`[${ErrorCodes.UnsupportedObjectType}] Unsupported M1 chart type: ${chartType}`);
  }
}

export function bindM1WpsChart(
  chartObj: any,
  chartType: string,
  aux: WpsAuxPlacement,
  payload: M1WpsBuiltPayload,
  themeId: string,
  title: string
): string[] {
  const ch = chartObj.Chart;
  const ws = aux.sheet;
  const theme = getTheme(themeId);
  const degradedFlags: string[] = [];

  while (Number(ch.SeriesCollection().Count ?? 0) > 0) ch.SeriesCollection(1).Delete();

  switch (chartType.toLowerCase()) {
    case 'pareto': {
      const p = payload.paretoPlan!;
      const r1 = aux.startRow + 1;
      const r2 = aux.startRow + p.items.length;
      const catRng = ws.Range(ws.Cells.Item(r1, aux.startCol), ws.Cells.Item(r2, aux.startCol));
      ch.ChartType = XL_COLUMN_CLUSTERED;

      const sBar = ch.SeriesCollection().NewSeries();
      sBar.Name = '频数/金额';
      sBar.XValues = catRng;
      sBar.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 1), ws.Cells.Item(r2, aux.startCol + 1));
      sBar.Format.Fill.ForeColor.RGB = theme.seriesRgb[0];
      styleWpsDataLabels(sBar, { position: 2 });

      const sCum = ch.SeriesCollection().NewSeries();
      sCum.Name = '累计占比';
      sCum.ChartType = XL_LINE_MARKERS;
      sCum.AxisGroup = XL_SECONDARY;
      sCum.XValues = catRng;
      sCum.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 2), ws.Cells.Item(r2, aux.startCol + 2));
      sCum.Format.Line.ForeColor.RGB = theme.accentRgb[1] ?? theme.seriesRgb[1];

      const sRef = ch.SeriesCollection().NewSeries();
      sRef.Name = '80% 基准线';
      sRef.ChartType = XL_LINE;
      sRef.AxisGroup = XL_SECONDARY;
      sRef.XValues = catRng;
      sRef.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 3), ws.Cells.Item(r2, aux.startCol + 3));
      sRef.Format.Line.ForeColor.RGB = theme.alertRgb;
      try { sRef.Format.Line.DashStyle = MSO_LINE_DASH; } catch { /* ignore */ }

      applyWpsChartBaseStyle(ch, title, 13.5, true);
      styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
      styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
      styleWpsAxis(ch, XL_VALUE, XL_SECONDARY, { showMajorGridlines: false, showAxisLine: false, numberFormat: '0%' });
      try {
        ch.Axes(XL_VALUE, XL_PRIMARY).MinimumScale = 0;
        ch.Axes(XL_VALUE, XL_SECONDARY).MinimumScale = 0;
        ch.Axes(XL_VALUE, XL_SECONDARY).MaximumScale = 1;
      } catch { /* ignore */ }
      break;
    }

    case 'spc': {
      const p = payload.spcPlan!;
      const r1 = aux.startRow + 1;
      const r2 = aux.startRow + p.points.length;
      const xRng = ws.Range(ws.Cells.Item(r1, aux.startCol), ws.Cells.Item(r2, aux.startCol));
      ch.ChartType = XL_LINE_MARKERS;

      const sVal = ch.SeriesCollection().NewSeries();
      sVal.Name = '实测值';
      sVal.XValues = xRng;
      sVal.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 1), ws.Cells.Item(r2, aux.startCol + 1));
      sVal.Format.Line.ForeColor.RGB = theme.seriesRgb[0];

      const addRef = (name: string, colOffset: number, color: number, dashed: boolean) => {
        const s = ch.SeriesCollection().NewSeries();
        s.ChartType = XL_LINE;
        s.Name = name;
        s.XValues = xRng;
        s.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + colOffset), ws.Cells.Item(r2, aux.startCol + colOffset));
        s.Format.Line.ForeColor.RGB = color;
        if (dashed) { try { s.Format.Line.DashStyle = MSO_LINE_DASH; } catch { /* ignore */ } }
      };
      addRef(`UCL (${p.ucl.toFixed(2)})`, 2, theme.alertRgb, true);
      addRef(`CL (${p.cl.toFixed(2)})`, 3, theme.mutedRgb[0], false);
      addRef(`LCL (${p.lcl.toFixed(2)})`, 4, theme.alertRgb, true);

      const sOut = ch.SeriesCollection().NewSeries();
      sOut.ChartType = XL_LINE_MARKERS;
      sOut.Name = '越界告警点';
      sOut.XValues = xRng;
      sOut.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 5), ws.Cells.Item(r2, aux.startCol + 5));
      try {
        sOut.Format.Line.Visible = 0;
        sOut.MarkerStyle = XL_MARKER_CIRCLE;
        sOut.MarkerSize = 8;
        sOut.MarkerForegroundColor = theme.alertRgb;
        sOut.MarkerBackgroundColor = theme.alertRgb;
      } catch { /* ignore */ }

      applyWpsChartBaseStyle(ch, title, 13.5, true);
      styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
      styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
      break;
    }

    case 'gantt': {
      const p = payload.ganttPlan!;
      const r1 = aux.startRow + 1;
      const r2 = aux.startRow + p.tasks.length;
      const catRng = ws.Range(ws.Cells.Item(r1, aux.startCol), ws.Cells.Item(r2, aux.startCol));
      ch.ChartType = XL_BAR_STACKED;

      const sSpacer = ch.SeriesCollection().NewSeries();
      sSpacer.Name = '起始占位';
      sSpacer.XValues = catRng;
      sSpacer.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 1), ws.Cells.Item(r2, aux.startCol + 1));
      sSpacer.Format.Fill.Visible = 0;
      sSpacer.Format.Line.Visible = 0;

      const sDur = ch.SeriesCollection().NewSeries();
      sDur.Name = '持续工期';
      sDur.XValues = catRng;
      sDur.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 2), ws.Cells.Item(r2, aux.startCol + 2));
      sDur.Format.Fill.ForeColor.RGB = theme.seriesRgb[0];
      styleWpsDataLabels(sDur, { numberFormat: '0"天"' });

      applyWpsChartBaseStyle(ch, title, 13.5, false);
      styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
      styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, numberFormat: 'm/d' });
      try {
        ch.Axes(XL_CATEGORY, XL_PRIMARY).ReversePlotOrder = true;
        ch.Axes(XL_VALUE, XL_PRIMARY).MinimumScale = p.minStartSerial;
        ch.Axes(XL_VALUE, XL_PRIMARY).MaximumScale = p.maxEndSerial;
      } catch { /* ignore */ }
      break;
    }

    case 'dumbbell': {
      const p = payload.dumbbellPlan!;
      const r1 = aux.startRow + 1;
      const r2 = aux.startRow + p.items.length;
      ch.ChartType = XL_XY_SCATTER;
      const yRng = ws.Range(ws.Cells.Item(r1, aux.startCol + 1), ws.Cells.Item(r2, aux.startCol + 1));

      const sPre = ch.SeriesCollection().NewSeries();
      sPre.Name = '前期值';
      sPre.XValues = ws.Range(ws.Cells.Item(r1, aux.startCol + 2), ws.Cells.Item(r2, aux.startCol + 2));
      sPre.Values = yRng;
      try {
        sPre.MarkerStyle = XL_MARKER_CIRCLE;
        sPre.MarkerSize = 8;
        sPre.MarkerForegroundColor = theme.seriesRgb[0];
        sPre.MarkerBackgroundColor = 0xffffff;
        sPre.ErrorBar(
          XL_ERROR_BAR_X,
          XL_ERROR_BAR_BOTH,
          XL_ERROR_BAR_CUSTOM,
          ws.Range(ws.Cells.Item(r1, aux.startCol + 4), ws.Cells.Item(r2, aux.startCol + 4)),
          ws.Range(ws.Cells.Item(r1, aux.startCol + 5), ws.Cells.Item(r2, aux.startCol + 5))
        );
        sPre.ErrorBars.EndStyle = XL_NO_CAP;
      } catch {
        degradedFlags.push('wpsStaticOrHelperErrorBar');
      }

      const sPost = ch.SeriesCollection().NewSeries();
      sPost.Name = '后期值';
      sPost.XValues = ws.Range(ws.Cells.Item(r1, aux.startCol + 3), ws.Cells.Item(r2, aux.startCol + 3));
      sPost.Values = yRng;
      try {
        sPost.MarkerStyle = XL_MARKER_CIRCLE;
        sPost.MarkerSize = 8;
        const accent = theme.accentRgb[1] ?? theme.seriesRgb[1];
        sPost.MarkerForegroundColor = accent;
        sPost.MarkerBackgroundColor = accent;
      } catch { /* ignore */ }

      const sLbl = ch.SeriesCollection().NewSeries();
      sLbl.Name = '标签辅助';
      sLbl.XValues = ws.Range(ws.Cells.Item(r1, aux.startCol + 6), ws.Cells.Item(r2, aux.startCol + 6));
      sLbl.Values = yRng;
      try {
        sLbl.MarkerStyle = XL_MARKER_NONE;
        sLbl.HasDataLabels = true;
        const dl = typeof sLbl.DataLabels === 'function' ? sLbl.DataLabels() : sLbl.DataLabels;
        dl.ShowValue = false;
        dl.ShowRange = true;
        dl.Format.TextFrame2.TextRange.InsertChartField(
          7,
          ws.Range(ws.Cells.Item(r1, aux.startCol), ws.Cells.Item(r2, aux.startCol)).Address,
          0
        );
      } catch {
        degradedFlags.push('wpsManualCategoryLabels');
      }

      applyWpsChartBaseStyle(ch, title, 13.5, true);
      styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: true });
      styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: false });
      try { ch.Axes(XL_VALUE, XL_PRIMARY).TickLabelPosition = XL_TICK_LABEL_NONE; } catch { /* ignore */ }
      break;
    }

    case 'tornado': {
      const p = payload.tornadoPlan!;
      const r1 = aux.startRow + 1;
      const r2 = aux.startRow + p.items.length;
      const catRng = ws.Range(ws.Cells.Item(r1, aux.startCol), ws.Cells.Item(r2, aux.startCol));
      ch.ChartType = XL_BAR_CLUSTERED;

      const sLeft = ch.SeriesCollection().NewSeries();
      sLeft.Name = String(payload.matrix[0]?.[1] ?? '左侧');
      sLeft.XValues = catRng;
      sLeft.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 1), ws.Cells.Item(r2, aux.startCol + 1));
      sLeft.Format.Fill.ForeColor.RGB = theme.seriesRgb[0];
      styleWpsDataLabels(sLeft, { numberFormat: p.axisNumberFormat });

      const sRight = ch.SeriesCollection().NewSeries();
      sRight.Name = String(payload.matrix[0]?.[2] ?? '右侧');
      sRight.XValues = catRng;
      sRight.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 2), ws.Cells.Item(r2, aux.startCol + 2));
      sRight.Format.Fill.ForeColor.RGB = theme.accentRgb[1] ?? theme.seriesRgb[1];
      styleWpsDataLabels(sRight, { numberFormat: p.axisNumberFormat });

      try {
        ch.ChartGroups(1).Overlap = 100;
        ch.ChartGroups(1).GapWidth = 65;
      } catch { /* ignore */ }

      applyWpsChartBaseStyle(ch, title, 13.5, true);
      styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
      styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, numberFormat: p.axisNumberFormat });
      try {
        ch.Axes(XL_CATEGORY, XL_PRIMARY).TickLabelPosition = XL_TICK_LABEL_LOW;
        ch.Axes(XL_CATEGORY, XL_PRIMARY).ReversePlotOrder = true;
      } catch { /* ignore */ }
      break;
    }

    case 'quadrant': {
      const p = payload.quadrantPlan!;
      const r1 = aux.startRow + 1;
      const r2 = aux.startRow + p.points.length;
      ch.ChartType = XL_XY_SCATTER;

      const sPts = ch.SeriesCollection().NewSeries();
      sPts.Name = '观测样本';
      sPts.XValues = ws.Range(ws.Cells.Item(r1, aux.startCol + 1), ws.Cells.Item(r2, aux.startCol + 1));
      sPts.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 2), ws.Cells.Item(r2, aux.startCol + 2));
      try {
        sPts.MarkerStyle = XL_MARKER_CIRCLE;
        sPts.MarkerSize = 8;
        sPts.MarkerForegroundColor = theme.seriesRgb[0];
        sPts.MarkerBackgroundColor = theme.seriesRgb[0];
      } catch { /* ignore */ }

      const sV = ch.SeriesCollection().NewSeries();
      sV.ChartType = XL_XY_SCATTER_LINES_NO_MARKERS;
      sV.Name = `X基准 (${p.xCross.toFixed(2)})`;
      sV.XValues = [p.xCross, p.xCross];
      sV.Values = [p.yMin, p.yMax];
      try { sV.Format.Line.ForeColor.RGB = theme.mutedRgb[0]; sV.Format.Line.DashStyle = MSO_LINE_DASH; } catch { /* ignore */ }

      const sH = ch.SeriesCollection().NewSeries();
      sH.ChartType = XL_XY_SCATTER_LINES_NO_MARKERS;
      sH.Name = `Y基准 (${p.yCross.toFixed(2)})`;
      sH.XValues = [p.xMin, p.xMax];
      sH.Values = [p.yCross, p.yCross];
      try { sH.Format.Line.ForeColor.RGB = theme.mutedRgb[0]; sH.Format.Line.DashStyle = MSO_LINE_DASH; } catch { /* ignore */ }

      applyWpsChartBaseStyle(ch, title, 13.5, false);
      styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: true });
      styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: true });
      try {
        ch.Axes(XL_CATEGORY, XL_PRIMARY).TickLabelPosition = XL_TICK_LABEL_LOW;
        ch.Axes(XL_VALUE, XL_PRIMARY).TickLabelPosition = XL_TICK_LABEL_LOW;
      } catch { /* ignore */ }
      break;
    }

    case 'lollipop': {
      const p = payload.lollipopPlan!;
      const r1 = aux.startRow + 1;
      const r2 = aux.startRow + p.items.length;
      ch.ChartType = XL_XY_SCATTER;
      const xRng = ws.Range(ws.Cells.Item(r1, aux.startCol + 1), ws.Cells.Item(r2, aux.startCol + 1));

      const sDot = ch.SeriesCollection().NewSeries();
      sDot.Name = '数值';
      sDot.XValues = xRng;
      sDot.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 2), ws.Cells.Item(r2, aux.startCol + 2));
      try {
        sDot.MarkerStyle = XL_MARKER_CIRCLE;
        sDot.MarkerSize = 9;
        sDot.MarkerForegroundColor = theme.seriesRgb[0];
        sDot.MarkerBackgroundColor = theme.seriesRgb[0];
        sDot.ErrorBar(
          XL_ERROR_BAR_Y,
          XL_ERROR_BAR_BOTH,
          XL_ERROR_BAR_CUSTOM,
          ws.Range(ws.Cells.Item(r1, aux.startCol + 4), ws.Cells.Item(r2, aux.startCol + 4)),
          ws.Range(ws.Cells.Item(r1, aux.startCol + 3), ws.Cells.Item(r2, aux.startCol + 3))
        );
        sDot.ErrorBars.EndStyle = XL_NO_CAP;
      } catch {
        degradedFlags.push('wpsStaticOrHelperErrorBar');
      }
      styleWpsDataLabels(sDot);

      const sLbl = ch.SeriesCollection().NewSeries();
      sLbl.Name = '分类标签';
      sLbl.XValues = xRng;
      sLbl.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 5), ws.Cells.Item(r2, aux.startCol + 5));
      try {
        sLbl.MarkerStyle = XL_MARKER_NONE;
        sLbl.HasDataLabels = true;
        const dl = typeof sLbl.DataLabels === 'function' ? sLbl.DataLabels() : sLbl.DataLabels;
        dl.ShowValue = false;
        dl.ShowRange = true;
        dl.Format.TextFrame2.TextRange.InsertChartField(
          7,
          ws.Range(ws.Cells.Item(r1, aux.startCol), ws.Cells.Item(r2, aux.startCol)).Address,
          0
        );
      } catch {
        degradedFlags.push('wpsManualCategoryLabels');
      }

      applyWpsChartBaseStyle(ch, title, 13.5, false);
      styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
      styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
      try { ch.Axes(XL_CATEGORY, XL_PRIMARY).TickLabelPosition = XL_TICK_LABEL_NONE; } catch { /* ignore */ }
      break;
    }
  }

  return degradedFlags;
}

export function bindWpsSpcMrSubchart(mrChartObj: any, aux: WpsAuxPlacement, plan: SpcPlan, themeId: string, title: string): void {
  const ch = mrChartObj.Chart;
  const ws = aux.sheet;
  const theme = getTheme(themeId);
  while (Number(ch.SeriesCollection().Count ?? 0) > 0) ch.SeriesCollection(1).Delete();

  const r1 = aux.startRow + 1;
  const r2 = aux.startRow + plan.points.length;
  const xRng = ws.Range(ws.Cells.Item(r1, aux.startCol), ws.Cells.Item(r2, aux.startCol));
  ch.ChartType = XL_LINE_MARKERS;

  const sMr = ch.SeriesCollection().NewSeries();
  sMr.Name = '移动极差 MR';
  sMr.XValues = xRng;
  sMr.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 6), ws.Cells.Item(r2, aux.startCol + 6));
  sMr.Format.Line.ForeColor.RGB = theme.seriesRgb[0];

  const sUcl = ch.SeriesCollection().NewSeries();
  sUcl.ChartType = XL_LINE;
  sUcl.Name = `UCL_MR (${plan.uclMr.toFixed(2)})`;
  sUcl.XValues = xRng;
  sUcl.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 7), ws.Cells.Item(r2, aux.startCol + 7));
  sUcl.Format.Line.ForeColor.RGB = theme.alertRgb;

  const sCl = ch.SeriesCollection().NewSeries();
  sCl.ChartType = XL_LINE;
  sCl.Name = `CL_MR (${plan.mrBar.toFixed(2)})`;
  sCl.XValues = xRng;
  sCl.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 8), ws.Cells.Item(r2, aux.startCol + 8));
  sCl.Format.Line.ForeColor.RGB = theme.mutedRgb[0];

  // Important #6: bind column 9 (MR越界) outlier markers
  const sMrOut = ch.SeriesCollection().NewSeries();
  sMrOut.ChartType = XL_LINE_MARKERS;
  sMrOut.Name = 'MR越界点';
  sMrOut.XValues = xRng;
  sMrOut.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 9), ws.Cells.Item(r2, aux.startCol + 9));
  try {
    sMrOut.Format.Line.Visible = 0;
    sMrOut.MarkerStyle = XL_MARKER_CIRCLE;
    sMrOut.MarkerSize = 8;
    sMrOut.MarkerForegroundColor = theme.alertRgb;
    sMrOut.MarkerBackgroundColor = theme.alertRgb;
  } catch { /* ignore */ }

  applyWpsChartBaseStyle(ch, `${title} · MR 移动极差副图`, 12.5, true);
  styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
  styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, axisTitle: 'MR' });
  try { ch.Axes(XL_VALUE, XL_PRIMARY).MinimumScale = 0; } catch { /* ignore */ }
}
