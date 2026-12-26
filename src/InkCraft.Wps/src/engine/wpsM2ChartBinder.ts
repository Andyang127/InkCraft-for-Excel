import { calculateBullet, type BulletItemInput, type BulletPlan } from '../charts/bullet';
import { calculateGauge, type GaugePlan } from '../charts/gauge';
import { calculatePanelLayout, type PanelLayoutPlan } from '../charts/panel';
import { calculateSlope, type SlopePlan } from '../charts/slope';
import { calculateStep, type StepMode, type StepPlan } from '../charts/step';
import { ErrorCodes, type SeriesRoleEntry } from '../charts/types';
import { calculateWaffle } from '../charts/waffle';
import type { SanitizedTableResult } from '../data/dataSanitizer';
import type { GridRect } from '../data/dynamicRangeExpander';
import { computeBulletTargetCapWidth, designTokens } from '../design/designTokens';
import { findCanvasSlot, type CanvasRect } from '../layout/canvasLayoutEngine';
import {
  attachWpsChartMetadata,
  buildSheetRangeRef,
  getOrCreateWpsSheet,
  type WpsAuxPlacement,
  type WpsMetadataPayload,
  type WpsWorkbookLike
} from '../poc2/wpsAuxWriter';
import { getTheme } from '../styling/themeRegistry';
import {
  applyWpsChartBaseStyle,
  shouldShowWpsDataLabels,
  styleWpsAxis,
  styleWpsDataLabels
} from '../styling/wpsChartThemeStyler';

export interface M2WpsBuildOptions {
  stepMode?: StepMode;
  gaugeSegments?: 3 | 5;
  panelSubtype?: 'line' | 'column' | 'area';
  panelColumns?: number;
}

export interface M2WpsFormulaBlock {
  startColOffset: number;
  formulas: string[][];
}

export interface M2WpsBuiltPayload {
  matrix: unknown[][];
  roles: SeriesRoleEntry[];
  refreshMode: 'liveFormula' | 'staticSnapshot';
  slopePlan?: SlopePlan;
  stepPlan?: StepPlan;
  bulletPlan?: BulletPlan;
  gaugePlan?: GaugePlan;
  panelPlan?: PanelLayoutPlan;
  panelIsNumericX?: boolean;
  panelSubtype?: 'line' | 'column' | 'area';
  formulaBlock?: M2WpsFormulaBlock;
  calcWarnings: string[];
}

const M2_SINGLE_CHART_TYPES = new Set(['slope', 'step', 'bullet', 'gauge']);
const M2_ALL_TYPES = new Set(['slope', 'step', 'bullet', 'gauge', 'waffle', 'panel']);

const XL_BAR_CLUSTERED = 57;
const XL_BAR_STACKED = 58;
const XL_LINE_MARKERS = 65;
const XL_XY_SCATTER = -4169;
const XL_XY_SCATTER_LINES_NO_MARKERS = 75;
const XL_PIE = 5;
const XL_DOUGHNUT = -4120;
const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_PRIMARY = 1;
const XL_SECONDARY = 2;
const XL_MARKER_CIRCLE = 8;
const XL_MARKER_DIAMOND = 2;
const XL_CELL_VALUE = 1;
const XL_GREATER = 5;
const XL_LESS_EQUAL = 8;

const COLOR_UP = designTokens.semanticBgr.slopeUp;
const COLOR_DOWN = designTokens.semanticBgr.slopeDown;
const COLOR_FLAT = designTokens.semanticBgr.slopeFlat;
const COLOR_BAND1 = designTokens.semanticBgr.bulletBand1;
const COLOR_BAND2 = designTokens.semanticBgr.bulletBand2;
const COLOR_BAND3 = designTokens.semanticBgr.bulletBand3;
const COLOR_NEEDLE = designTokens.semanticBgr.gaugeNeedle;
const COLOR_WHITE = 0xffffff;
const COLOR_GAUGE_LOW = designTokens.semanticBgr.gaugeBand1;
const COLOR_GAUGE_MID = designTokens.semanticBgr.gaugeBand2;
const COLOR_GAUGE_HIGH = designTokens.semanticBgr.gaugeBand3;
const COLOR_WAFFLE_EMPTY = designTokens.semanticBgr.waffleEmpty;

function colToLetters(col: number): string {
  let n = col;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function cellRef(sheetName: string, row: number, col: number): string {
  return buildSheetRangeRef(sheetName, `$${colToLetters(col)}$${row}`);
}

export function isM2WpsChartType(chartType: string): boolean {
  return M2_ALL_TYPES.has(chartType.toLowerCase());
}

export function isM2SingleChartType(chartType: string): boolean {
  return M2_SINGLE_CHART_TYPES.has(chartType.toLowerCase());
}

export function getM2MinCols(chartType: string): number {
  switch (chartType.toLowerCase()) {
    case 'slope':
    case 'panel':
      return 3;
    case 'step':
      return 2;
    case 'bullet':
      return 4;
    case 'gauge':
    case 'waffle':
      return 1;
    default:
      return 2;
  }
}

export function getM2MinCleanRows(chartType: string): number {
  switch (chartType.toLowerCase()) {
    case 'slope':
    case 'bullet':
    case 'gauge':
    case 'waffle':
      return 1;
    default:
      return 2;
  }
}

export function getM2NumericCols(chartType: string, totalCols: number): number[] {
  const t = chartType.toLowerCase();
  if (t === 'slope') return totalCols >= 3 ? [1, 2] : [1];
  if (t === 'step') return [0, 1];
  if (t === 'bullet') {
    const cols: number[] = [];
    for (let c = 1; c < totalCols; c++) cols.push(c);
    return cols;
  }
  if (t === 'gauge') {
    if (totalCols === 1) return [0];
    const cols: number[] = [];
    for (let c = 1; c < totalCols; c++) cols.push(c);
    return cols;
  }
  if (t === 'waffle') return totalCols >= 2 ? [1] : [0];
  if (t === 'panel') {
    const cols: number[] = [];
    for (let c = 1; c < totalCols; c++) cols.push(c);
    return cols;
  }
  return totalCols >= 2 ? [1] : [0];
}

export function buildM2WpsPayload(
  chartType: string,
  sanitized: SanitizedTableResult,
  sourceSheetName: string,
  sourceRect: GridRect,
  hasHeader: boolean,
  options: M2WpsBuildOptions = {}
): M2WpsBuiltPayload {
  switch (chartType.toLowerCase()) {
    case 'slope': {
      const res = calculateSlope(
        sanitized.cleanRows.map((r) => ({
          name: String(r[0] ?? ''),
          startValue: Number(r[1]),
          endValue: Number(r[2])
        }))
      );
      if (!res.success || !res.value) {
        throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage}`);
      }
      const p = res.value;
      const hStart = sanitized.headers[1] || '期初';
      const hEnd = sanitized.headers[2] || '期末';
      const matrix: unknown[][] = [
        ['类别', hStart, hEnd, '差值', '方向'],
        ...p.items.map((it) => [it.name, it.startValue, it.endValue, it.delta, it.direction])
      ];
      return {
        matrix,
        roles: res.seriesRoles,
        refreshMode: 'staticSnapshot',
        slopePlan: p,
        calcWarnings: []
      };
    }

    case 'step': {
      const mode: StepMode = options.stepMode === 'step-before' ? 'step-before' : 'step-after';
      const res = calculateStep(
        sanitized.cleanRows.map((r) => ({ x: Number(r[0]), y: Number(r[1]) })),
        { mode }
      );
      if (!res.success || !res.value) {
        throw new Error(`[${res.errorCode ?? ErrorCodes.InsufficientSampleOrStat}] ${res.errorMessage}`);
      }
      const p = res.value;
      const matrix: unknown[][] = [
        [sanitized.headers[0] || 'X', sanitized.headers[1] || '阶梯值'],
        ...p.expandedPoints.map((pt) => [pt.x, pt.y])
      ];
      return {
        matrix,
        roles: res.seriesRoles,
        refreshMode: 'staticSnapshot',
        stepPlan: p,
        calcWarnings: []
      };
    }

    case 'bullet': {
      const cols = sanitized.headers.length;
      const items: BulletItemInput[] = sanitized.cleanRows.map((r) => {
        const name = String(r[0] ?? '');
        const actual = Number(r[1]);
        const target = Number(r[2]);
        const poor = cols >= 4 ? Number(r[3]) : Math.max(0, target * 0.6);
        const medium = cols >= 5 ? Number(r[4]) : Math.max(poor + 1, target * 0.85);
        const good = cols >= 6 ? Number(r[5]) : Math.max(medium + 1, Math.max(actual, target) * 1.15);
        return { name, actual, target, poor, medium, good };
      });
      const res = calculateBullet(items);
      if (!res.success || !res.value) {
        throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage}`);
      }
      const p = res.value;
      const matrix: unknown[][] = [
        ['指标', '差(Band1)', '中(Band2)', '优(Band3)', '实际值', '目标值', '目标Y'],
        ...p.rows.map((row, idx) => [
          row.name,
          row.band1Width,
          row.band2Width,
          row.band3Width,
          row.actual,
          row.target,
          idx + 1
        ])
      ];

      const dataStartRow = sourceRect.startRow + (hasHeader ? 1 : 0);
      const formulas: string[][] = p.rows.map((row, i) => {
        const sr = dataStartRow + i;
        const cAct = cellRef(sourceSheetName, sr, sourceRect.startCol + 1);
        const cTgt = cellRef(sourceSheetName, sr, sourceRect.startCol + 2);
        const cPoor = cols >= 4 ? cellRef(sourceSheetName, sr, sourceRect.startCol + 3) : String(row.band1Width);
        const cMed = cols >= 5 ? cellRef(sourceSheetName, sr, sourceRect.startCol + 4) : String(row.band1Width + row.band2Width);
        const cGood = cols >= 6 ? cellRef(sourceSheetName, sr, sourceRect.startCol + 5) : String(row.band1Width + row.band2Width + row.band3Width);
        return [
          `=MAX(0,${cPoor})`,
          `=MAX(0,${cMed}-${cPoor})`,
          `=MAX(0,${cGood}-${cMed})`,
          `=${cAct}`,
          `=${cTgt}`
        ];
      });

      const expectedDataRows = Math.max(0, sourceRect.rows - (hasHeader ? 1 : 0));
      const hasSkippedRows = sanitized.cleanRows.length !== expectedDataRows;
      const warnings = res.warnings.map((w) => w.message);
      if (hasSkippedRows) {
        warnings.push('源选区包含空行或无效行，子弹图已安全降级为静态快照模式以避免公式行号错位。');
      }

      return {
        matrix,
        roles: res.seriesRoles,
        refreshMode: hasSkippedRows ? 'staticSnapshot' : 'liveFormula',
        bulletPlan: p,
        formulaBlock: hasSkippedRows ? undefined : { startColOffset: 1, formulas },
        calcWarnings: warnings
      };
    }

    case 'gauge': {
      const row = sanitized.cleanRows[0];
      const cols = row.length;
      const current = cols === 1 ? Number(row[0]) : Number(row[1]);
      const min = cols >= 4 ? Number(row[2]) : 0;
      const max = cols >= 4 ? Number(row[3]) : 1;
      const thresholds: number[] = [];
      if (cols >= 6) {
        thresholds.push(Number(row[4]), Number(row[5]));
      }
      if (cols >= 8) {
        thresholds.push(Number(row[6]), Number(row[7]));
      }
      if (options.gaugeSegments === 5 && thresholds.length < 4 && max > min) {
        thresholds.length = 0;
        const span = max - min;
        thresholds.push(min + span * 0.2, min + span * 0.4, min + span * 0.6, min + span * 0.8);
      }
      const res = calculateGauge({ current, min, max, thresholds });
      if (!res.success || !res.value) {
        throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage}`);
      }
      const p = res.value;
      const rowCount = Math.max(p.donutSlices.length, p.pointerSlices.length);
      const matrix: unknown[][] = [['分段', '底环切片', '指针切片']];
      for (let i = 0; i < rowCount; i++) {
        matrix.push([
          i < p.bandCount ? `区间${i + 1}` : i === p.bandCount ? '下半透明' : `指针${i + 1}`,
          i < p.donutSlices.length ? p.donutSlices[i] : null,
          i < p.pointerSlices.length ? p.pointerSlices[i] : null
        ]);
      }
      return {
        matrix,
        roles: res.seriesRoles,
        refreshMode: 'staticSnapshot',
        gaugePlan: p,
        calcWarnings: res.warnings.map((w) => w.message)
      };
    }

    case 'panel': {
      const rawXs = sanitized.cleanRows.map((r) => Number(r[0]));
      const isNumericX = rawXs.every((v) => Number.isFinite(v));
      const xValues = isNumericX ? rawXs : sanitized.cleanRows.map((_, idx) => idx + 1);
      const seriesInputs: Array<{ name: string; values: number[] }> = [];
      for (let c = 1; c < sanitized.headers.length; c++) {
        seriesInputs.push({
          name: sanitized.headers[c] || `系列${c}`,
          values: sanitized.cleanRows.map((r) => Number(r[c]))
        });
      }
      const colsOverride = options.panelColumns && options.panelColumns > 0 ? options.panelColumns : undefined;
      const res = calculatePanelLayout(xValues, seriesInputs, colsOverride);
      if (!res.success || !res.value) {
        throw new Error(`[${res.errorCode ?? ErrorCodes.InsufficientSampleOrStat}] ${res.errorMessage}`);
      }
      const matrix: unknown[][] = [
        [sanitized.headers[0] || 'X', ...seriesInputs.map((s) => s.name)],
        ...sanitized.cleanRows.map((r, idx) => [
          isNumericX ? xValues[idx] : String(r[0] ?? idx + 1),
          ...seriesInputs.map((s) => s.values[idx])
        ])
      ];
      return {
        matrix,
        roles: res.seriesRoles,
        refreshMode: 'staticSnapshot',
        panelPlan: res.value,
        panelIsNumericX: isNumericX,
        panelSubtype: options.panelSubtype ?? 'line',
        calcWarnings: res.warnings.map((w) => w.message)
      };
    }

    default:
      throw new Error(`[${ErrorCodes.UnsupportedObjectType}] Unsupported M2 chart type: ${chartType}`);
  }
}

export function bindM2WpsChart(
  chartObj: any,
  chartType: string,
  aux: WpsAuxPlacement,
  payload: M2WpsBuiltPayload,
  themeId: string,
  title: string
): string[] {
  const ch = chartObj.Chart;
  const ws = aux.sheet;
  const theme = getTheme(themeId);
  const degradedFlags: string[] = [];

  while (Number(ch.SeriesCollection().Count ?? 0) > 0) ch.SeriesCollection(1).Delete();

  switch (chartType.toLowerCase()) {
    case 'slope': {
      const p = payload.slopePlan!;
      ch.ChartType = XL_LINE_MARKERS;
      const xRange = ws.Range(
        ws.Cells.Item(aux.startRow, aux.startCol + 1),
        ws.Cells.Item(aux.startRow, aux.startCol + 2)
      );
      for (let i = 0; i < p.items.length; i++) {
        const it = p.items[i];
        const r = aux.startRow + 1 + i;
        const s = ch.SeriesCollection().NewSeries();
        s.Name = it.name;
        s.XValues = xRange;
        s.Values = ws.Range(ws.Cells.Item(r, aux.startCol + 1), ws.Cells.Item(r, aux.startCol + 2));
        const rgb = it.direction === 'up' ? COLOR_UP : it.direction === 'down' ? COLOR_DOWN : COLOR_FLAT;
        s.Format.Line.ForeColor.RGB = rgb;
        s.Format.Line.Weight = it.direction === 'flat' ? 1.5 : 2.25;
        try {
          s.MarkerStyle = XL_MARKER_CIRCLE;
          s.MarkerSize = 6;
          s.MarkerForegroundColor = rgb;
          s.MarkerBackgroundColor = rgb;
        } catch { /* ignore */ }
        styleWpsDataLabels(s);
        if (shouldShowWpsDataLabels()) {
          try {
            s.Points(1).DataLabel.Position = -4131; // xlLabelPositionLeft
            s.Points(2).DataLabel.Position = -4152; // xlLabelPositionRight
          } catch { /* ignore */ }
        }
      }
      applyWpsChartBaseStyle(ch, title, 13.5, true);
      styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
      styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
      return degradedFlags;
    }

    case 'step': {
      const p = payload.stepPlan!;
      const r1 = aux.startRow + 1;
      const r2 = aux.startRow + p.expandedPoints.length;
      ch.ChartType = XL_XY_SCATTER_LINES_NO_MARKERS;
      const s = ch.SeriesCollection().NewSeries();
      s.Name = title;
      s.XValues = ws.Range(ws.Cells.Item(r1, aux.startCol), ws.Cells.Item(r2, aux.startCol));
      s.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 1), ws.Cells.Item(r2, aux.startCol + 1));
      s.Format.Line.ForeColor.RGB = theme.seriesRgb[0];
      s.Format.Line.Weight = 2.25;
      applyWpsChartBaseStyle(ch, title, 13.5, false);
      styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
      styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
      return degradedFlags;
    }

    case 'bullet': {
      const p = payload.bulletPlan!;
      const r1 = aux.startRow + 1;
      const r2 = aux.startRow + p.rows.length;
      const catRng = ws.Range(ws.Cells.Item(r1, aux.startCol), ws.Cells.Item(r2, aux.startCol));
      ch.ChartType = XL_BAR_STACKED;

      const bandColors = [COLOR_BAND1, COLOR_BAND2, COLOR_BAND3];
      const bandNames = ['差', '中', '优'];
      for (let b = 0; b < 3; b++) {
        const sb = ch.SeriesCollection().NewSeries();
        sb.ChartType = XL_BAR_STACKED;
        sb.Name = bandNames[b];
        sb.XValues = catRng;
        sb.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 1 + b), ws.Cells.Item(r2, aux.startCol + 1 + b));
        sb.Format.Fill.ForeColor.RGB = bandColors[b];
        sb.Format.Line.Visible = 0;
      }
      try {
        ch.ChartGroups(1).GapWidth = 40;
        ch.ChartGroups(1).Overlap = 100;
      } catch { /* ignore */ }

      // Excel/WPS COM forbids xlBarStacked + xlXYScatter (0xB0D70194).
      // Use Secondary xlBarClustered (Overlap=100, GapWidth=180) for narrow Actual bar + Target ErrorBar vertical cap.
      const sAct = ch.SeriesCollection().NewSeries();
      sAct.Name = '实际值';
      sAct.XValues = catRng;
      sAct.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 4), ws.Cells.Item(r2, aux.startCol + 4));
      sAct.AxisGroup = XL_SECONDARY;
      try { sAct.ChartType = XL_BAR_CLUSTERED; } catch { /* ignore */ }
      sAct.Format.Fill.ForeColor.RGB = theme.seriesRgb[0];
      sAct.Format.Line.Visible = 0;
      styleWpsDataLabels(sAct, { position: 2 });

      const sTgt = ch.SeriesCollection().NewSeries();
      sTgt.Name = '目标值';
      sTgt.XValues = catRng;
      sTgt.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 5), ws.Cells.Item(r2, aux.startCol + 5));
      sTgt.AxisGroup = XL_SECONDARY;
      try { sTgt.ChartType = XL_BAR_CLUSTERED; } catch { /* ignore */ }
      sTgt.Format.Fill.Visible = 0;
      sTgt.Format.Line.Visible = 0;
      try {
        const capWidth = computeBulletTargetCapWidth(p.axisMax);
        sTgt.ErrorBar(1, 1, 1, capWidth, capWidth);
        sTgt.ErrorBars.EndStyle = 1;
        sTgt.ErrorBars.Format.Line.ForeColor.RGB = theme.alertRgb;
        sTgt.ErrorBars.Format.Line.Weight = 2.75;
      } catch { /* ignore */ }
      try {
        ch.ChartGroups(2).Overlap = 100;
        ch.ChartGroups(2).GapWidth = 180;
      } catch { /* ignore */ }

      applyWpsChartBaseStyle(ch, title, 13.5, true);
      styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
      styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
      try {
        ch.Axes(XL_VALUE, XL_PRIMARY).MinimumScale = 0;
        ch.Axes(XL_VALUE, XL_PRIMARY).MaximumScale = p.axisMax;
        const secVal = ch.Axes(XL_VALUE, XL_SECONDARY);
        secVal.MinimumScale = 0;
        secVal.MaximumScale = p.axisMax;
        secVal.TickLabelPosition = -4142; // xlTickLabelPositionNone
        secVal.MajorTickMark = -4142;
        secVal.MinorTickMark = -4142;
        secVal.Format.Line.Visible = 0;
      } catch { /* ignore */ }
      return degradedFlags;
    }

    case 'gauge': {
      const p = payload.gaugePlan!;
      const r1 = aux.startRow + 1;
      const rDonutEnd = aux.startRow + p.donutSlices.length;
      const rPtrEnd = aux.startRow + p.pointerSlices.length;
      ch.ChartType = XL_DOUGHNUT;

      const sDonut = ch.SeriesCollection().NewSeries();
      sDonut.ChartType = XL_DOUGHNUT;
      sDonut.Name = '刻度区间';
      sDonut.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 1), ws.Cells.Item(rDonutEnd, aux.startCol + 1));
      try {
        ch.ChartGroups(1).FirstSliceAngle = p.firstSliceAngle;
        ch.ChartGroups(1).DoughnutHoleSize = 62;
      } catch { /* ignore */ }

      const bandPalette =
        p.bandCount === 1
          ? [theme.seriesRgb[0]]
          : p.bandCount === 3
            ? [COLOR_GAUGE_LOW, COLOR_GAUGE_MID, COLOR_GAUGE_HIGH]
            : [COLOR_GAUGE_LOW, COLOR_GAUGE_MID, COLOR_BAND1, theme.seriesRgb[0], COLOR_GAUGE_HIGH];
      for (let i = 0; i < p.bandCount; i++) {
        try {
          sDonut.Points(i + 1).Format.Fill.ForeColor.RGB = bandPalette[i % bandPalette.length];
        } catch { /* ignore */ }
      }
      try {
        const bottomPt = sDonut.Points(p.donutSlices.length);
        bottomPt.Format.Fill.Visible = 0;
        bottomPt.Format.Line.Visible = 0;
      } catch { /* ignore */ }

      const sPtr = ch.SeriesCollection().NewSeries();
      sPtr.Name = '指针';
      sPtr.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 2), ws.Cells.Item(rPtrEnd, aux.startCol + 2));
      sPtr.AxisGroup = XL_SECONDARY;
      sPtr.ChartType = XL_PIE;
      try {
        ch.ChartGroups(2).FirstSliceAngle = p.firstSliceAngle;
        sPtr.Points(1).Format.Fill.Visible = 0;
        sPtr.Points(1).Format.Line.Visible = 0;
        sPtr.Points(2).Format.Fill.ForeColor.RGB = COLOR_NEEDLE;
        sPtr.Points(2).Format.Line.ForeColor.RGB = COLOR_NEEDLE;
        sPtr.Points(3).Format.Fill.Visible = 0;
        sPtr.Points(3).Format.Line.Visible = 0;
      } catch { /* ignore */ }

      const pctLabel = `${Math.round(p.clampedPct * 1000) / 10}%`;
      const dispLabel = Number.isInteger(p.displayValue) ? String(p.displayValue) : p.displayValue.toFixed(2);
      const gaugeTitle =
        payload.calcWarnings.length > 0
          ? `${title}（实测 ${dispLabel} · 指针钳位 ${pctLabel}）`
          : `${title}（${dispLabel} / ${pctLabel}）`;
      applyWpsChartBaseStyle(ch, gaugeTitle, 13.5, false);
      return degradedFlags;
    }

    default:
      return degradedFlags;
  }
}

export function createWpsWaffleRangeVisual(
  wb: WpsWorkbookLike,
  sheet: any,
  sanitized: SanitizedTableResult,
  id: string,
  themeId: string,
  auxMode: 'dedicatedSheet' | 'sameSheetRight',
  titleOverride?: string
): { success: boolean; errorCode?: string; message: string; warnings?: string[] } {
  const row = sanitized.cleanRows[0];
  const pct = row.length >= 2 ? Number(row[1]) : Number(row[0]);
  const res = calculateWaffle(pct);
  if (!res.success || !res.value) {
    return {
      success: false,
      errorCode: res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue,
      message: res.errorMessage ?? '华夫饼图数值非法。'
    };
  }
  const plan = res.value;
  const theme = getTheme(themeId);
  const useDedicated = auxMode === 'dedicatedSheet';
  const targetSheet = useDedicated ? getOrCreateWpsSheet(wb, '_InkCraft_Data') : sheet;

  let usedLastRow = 0;
  let usedLastCol = 0;
  try {
    const ur = targetSheet.UsedRange;
    if (ur && ur.Rows && typeof ur.Rows.Count === 'number') {
      usedLastRow = Number(ur.Row ?? 1) + Number(ur.Rows.Count) - 1;
    }
    if (ur && ur.Columns && typeof ur.Columns.Count === 'number') {
      usedLastCol = Number(ur.Column ?? 1) + Number(ur.Columns.Count) - 1;
    }
  } catch { /* ignore */ }

  // Review Focus #4 & Important #2: Place >= 2 blank rows below UsedRange AND strictly right of UsedRange columns
  // so NEITHER row heights NOR column widths of user tables / existing aux blocks are ever altered!
  const startRow = useDedicated ? (usedLastRow > 0 ? usedLastRow + 2 : 1) : usedLastRow + 3;
  const startCol = usedLastCol > 0 ? usedLastCol + 2 : 1;
  const label = titleOverride || (row.length >= 2 ? String(row[0] ?? '完成率') : sanitized.headers[0] || '完成率');
  const titleCell = targetSheet.Cells.Item(startRow, startCol);
  titleCell.Value2 = `${label}（${plan.highlightCount}%）`;
  try { titleCell.Font.Bold = true; titleCell.Font.Size = 11; } catch { /* ignore */ }

  const gridTop = startRow + 1;
  const gridBottom = gridTop + 9;
  const gridLeft = startCol;
  const gridRight = startCol + 9;
  const gridRange = targetSheet.Range(
    targetSheet.Cells.Item(gridTop, gridLeft),
    targetSheet.Cells.Item(gridBottom, gridRight)
  );
  gridRange.Value2 = plan.grid;

  try {
    gridRange.NumberFormat = ';;;';
    gridRange.Rows.RowHeight = 18;
    gridRange.Columns.ColumnWidth = 2.6;
    gridRange.Borders.Color = COLOR_WHITE;
    gridRange.Borders.Weight = 2;
  } catch { /* ignore */ }

  try {
    gridRange.FormatConditions.Delete();
    const fcHi = gridRange.FormatConditions.Add(XL_CELL_VALUE, XL_LESS_EQUAL, `=${plan.highlightCount}`);
    fcHi.Interior.Color = theme.seriesRgb[0];
    fcHi.Font.Color = theme.seriesRgb[0];
    const fcLo = gridRange.FormatConditions.Add(XL_CELL_VALUE, XL_GREATER, `=${plan.highlightCount}`);
    fcLo.Interior.Color = COLOR_WAFFLE_EMPTY;
    fcLo.Font.Color = COLOR_WAFFLE_EMPTY;
  } catch { /* ignore */ }

  for (let r = 0; r < 10; r++) {
    for (let c = 0; c < 10; c++) {
      const cell = targetSheet.Cells.Item(gridTop + r, gridLeft + c);
      try {
        cell.Interior.Color = plan.grid[r][c] <= plan.highlightCount ? theme.seriesRgb[0] : COLOR_WAFFLE_EMPTY;
      } catch { /* ignore */ }
    }
  }

  const fullAddr = `$${colToLetters(gridLeft)}$${startRow}:$${colToLetters(gridRight)}$${gridBottom}`;
  const refersTo = `=${buildSheetRangeRef(String(targetSheet.Name ?? ''), fullAddr)}`;
  const definedName = `_InkCraft_Range_${id}`;
  try {
    (wb as any).Names?.Add(definedName, refersTo);
  } catch { /* ignore */ }

  return {
    success: true,
    message: `已生成华夫饼图（${plan.highlightCount}%，已绑定命名区域 ${definedName}，落位于 ${targetSheet.Name}!${fullAddr}）。`
  };
}

export function createWpsPanelChartGroup(
  sheet: any,
  aux: WpsAuxPlacement,
  payload: M2WpsBuiltPayload,
  occupied: CanvasRect[],
  baseMeta: Omit<WpsMetadataPayload, 'id' | 'objectModel' | 'groupId' | 'memberIds'>,
  themeId: string,
  presetId: string
): { success: boolean; message: string; warnings: string[] } {
  const plan = payload.panelPlan!;
  const isNumericX = Boolean(payload.panelIsNumericX);
  const theme = getTheme(themeId);
  const ws = aux.sheet;

  const totalW = plan.gridCols * 240 + Math.max(0, plan.gridCols - 1) * 12;
  const totalH = plan.gridRows * 160 + Math.max(0, plan.gridRows - 1) * 12;
  const anchor = findCanvasSlot({ leftPt: 340, topPt: 16, widthPt: totalW, heightPt: totalH }, occupied, presetId);
  const memberIds = plan.subplots.map((_, i) => `${plan.groupId}_P${i + 1}`);
  const r1 = aux.startRow + 1;
  const r2 = aux.startRow + aux.rows - 1;
  const xRng = ws.Range(ws.Cells.Item(r1, aux.startCol), ws.Cells.Item(r2, aux.startCol));

  for (let i = 0; i < plan.subplots.length; i++) {
    const sp = plan.subplots[i];
    const co = sheet.ChartObjects().Add(
      anchor.leftPt + sp.leftPt,
      anchor.topPt + sp.topPt,
      sp.widthPt,
      sp.heightPt
    );
    const ch = co.Chart;
    while (Number(ch.SeriesCollection().Count ?? 0) > 0) ch.SeriesCollection(1).Delete();
    const subtype = payload.panelSubtype ?? 'line';
    ch.ChartType = subtype === 'column' ? 51 : subtype === 'area' ? 76 : (isNumericX ? XL_XY_SCATTER_LINES_NO_MARKERS : XL_LINE_MARKERS);

    const s = ch.SeriesCollection().NewSeries();
    s.Name = sp.name;
    s.XValues = xRng;
    s.Values = ws.Range(ws.Cells.Item(r1, aux.startCol + 1 + i), ws.Cells.Item(r2, aux.startCol + 1 + i));
    const rgb = theme.seriesRgb[i % theme.seriesRgb.length];
    s.Format.Line.ForeColor.RGB = rgb;
    s.Format.Line.Weight = 2;

    applyWpsChartBaseStyle(ch, sp.name, 11.5, false);
    styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
    styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });

    try {
      ch.Axes(XL_VALUE, XL_PRIMARY).MinimumScale = plan.yMin;
      ch.Axes(XL_VALUE, XL_PRIMARY).MaximumScale = plan.yMax;
      if (isNumericX) {
        ch.Axes(XL_CATEGORY, XL_PRIMARY).MinimumScale = plan.xMin;
        ch.Axes(XL_CATEGORY, XL_PRIMARY).MaximumScale = plan.xMax;
      }
    } catch { /* ignore */ }

    attachWpsChartMetadata(co, {
      ...baseMeta,
      id: memberIds[i],
      objectModel: 'ChartGroup',
      groupId: plan.groupId,
      memberIds
    });
  }

  return {
    success: true,
    message: `已生成面板图组（共 ${plan.subplots.length} 张子图，已锁定全局纵轴 [${plan.yMin}, ${plan.yMax}]，组 ID ${plan.groupId}）。`,
    warnings: payload.calcWarnings
  };
}
