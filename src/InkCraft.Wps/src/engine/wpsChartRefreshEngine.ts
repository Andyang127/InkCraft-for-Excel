import { calculateBoxplot } from '../charts/boxplot';
import { calculateHistogram } from '../charts/histogram';
import { calculateMekko } from '../charts/mekko';
import { calculateRose } from '../charts/rose';
import { ErrorCodes, type SeriesRoleEntry } from '../charts/types';
import { getChartTerm } from '../copy/terminologyRegistry';
import { sanitizeTable, type SanitizedTableResult } from '../data/dataSanitizer';
import { clampSelectionToUsedRange, detectRangeChange, type GridRect } from '../data/dynamicRangeExpander';
import { findCanvasSlot, type CanvasRect } from '../layout/canvasLayoutEngine';
import {
  allocateAndWriteWpsAux,
  attachWpsChartMetadata,
  buildSheetRangeRef,
  extractWpsMetadata,
  getOrCreateWpsSheet,
  type WpsAuxPlacement,
  type WpsMetadataPayload,
  type WpsWorkbookLike
} from '../poc2/wpsAuxWriter';
import { checkPerformanceRedline } from '../schemas/chartSchemaCatalog';
import { getTheme } from '../styling/themeRegistry';
import {
  applyWpsChartBaseStyle,
  restyleWpsChart,
  styleWpsAxis,
  styleWpsDataLabels
} from '../styling/wpsChartThemeStyler';
import { captureWpsChartState, restoreWpsChartState } from './wpsChartStatePreserver';
import {
  bindM1WpsChart,
  bindWpsSpcMrSubchart,
  buildM1WpsPayload,
  getM1MinCols,
  getM1NumericCols,
  isM1WpsChartType,
  type M1WpsBuiltPayload
} from './wpsM1ChartBinder';
import {
  bindM2WpsChart,
  buildM2WpsPayload,
  createWpsPanelChartGroup,
  createWpsWaffleRangeVisual,
  getM2MinCleanRows,
  getM2MinCols,
  getM2NumericCols,
  isM2WpsChartType,
  type M2WpsBuiltPayload
} from './wpsM2ChartBinder';
import { formatA1Rect, parseA1Rect, prepareTransactionalAuxUpdate } from './wpsTransactionalAuxManager';

export type SupportedChartType =
  | 'bar_reverse'
  | 'histogram'
  | 'boxplot'
  | 'mekko'
  | 'rose'
  | 'pareto'
  | 'spc'
  | 'gantt'
  | 'dumbbell'
  | 'tornado'
  | 'quadrant'
  | 'lollipop'
  | 'slope'
  | 'step'
  | 'bullet'
  | 'gauge'
  | 'waffle'
  | 'panel';

export interface CreateChartRequest {
  chartType: SupportedChartType;
  themeId?: string;
  canvasPreset?: string;
  auxMode?: 'dedicatedSheet' | 'sameSheetRight';
  title?: string;
  spcMode?: 'IMR' | 'ThreeSigma';
  clampLclToZero?: boolean;
  includeMrChart?: boolean;
  quadrantCrosshairMode?: 'mean' | 'median';
  stepMode?: 'step-after' | 'step-before';
  includeHiddenRows?: boolean;
  quartileMode?: 'INC' | 'EXC';
  histBinMode?: 'scott' | 'binWidth' | 'binCount';
  histBinWidth?: number;
  histBinCount?: number;
  roseScaleMode?: 'area' | 'radius';
  gaugeSegments?: 3 | 5;
  panelSubtype?: 'line' | 'column' | 'area';
  panelColumns?: number;
  confirmPerformanceLimit?: (prompt: string) => boolean;
}

export interface DirtyCheckResult {
  isInkCraftChart: boolean;
  isDirty: boolean;
  addedRows: number;
  removedRows: number;
  summary: string;
  proposedSourceRange?: string;
}

export interface EngineActionResult {
  success: boolean;
  errorCode?: string;
  message: string;
  warnings?: string[];
}

const SUPPORTED_REFRESH_TYPES = new Set([
  'bar_reverse',
  'histogram',
  'boxplot',
  'mekko',
  'rose',
  'pareto',
  'spc',
  'gantt',
  'dumbbell',
  'tornado',
  'quadrant',
  'lollipop',
  'slope',
  'step',
  'bullet',
  'gauge'
]);
const XL_COLUMN_CLUSTERED = 51;
const XL_COLUMN_STACKED = 52;
const XL_BAR_CLUSTERED = 57;
const XL_AREA_STACKED = 76;
const XL_RADAR_FILLED = 82;
const XL_XY_SCATTER = -4169;
const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_PRIMARY = 1;
const XL_COLUMNS = 2;
const XL_ERROR_BAR_DIR_Y = 1;
const XL_ERROR_BAR_INCLUDE_PLUS = 2;
const XL_ERROR_BAR_INCLUDE_MINUS = 3;
const XL_ERROR_BAR_TYPE_CUSTOM = -4114;

function getMinColsForChart(chartType: string): number {
  if (isM1WpsChartType(chartType)) return getM1MinCols(chartType);
  if (isM2WpsChartType(chartType)) return getM2MinCols(chartType);
  if (chartType === 'histogram' || chartType === 'boxplot') return 1;
  return 2;
}

function getMinCleanRowsForChart(chartType: string): number {
  if (isM2WpsChartType(chartType)) return getM2MinCleanRows(chartType);
  return 2;
}

function probeContiguousSource(srcSheet: any, prevRect: GridRect): { change: ReturnType<typeof detectRangeChange>; probeMatrix: unknown[][] } {
  const MAX_ROW = 1048576;
  const MAX_EXTRA = 5000;
  let chunkExtra = 200;
  let lastChange = detectRangeChange(prevRect, [], prevRect.startRow, prevRect.startCol);
  let lastMatrix: unknown[][] = [];

  while (chunkExtra <= MAX_EXTRA) {
    const endRow = Math.min(MAX_ROW, prevRect.startRow + prevRect.rows + chunkExtra - 1);
    const rng = srcSheet.Range(
      srcSheet.Cells.Item(prevRect.startRow, prevRect.startCol),
      srcSheet.Cells.Item(endRow, prevRect.startCol + prevRect.cols - 1)
    );
    lastMatrix = normalize2D(rng.Value2);
    lastChange = detectRangeChange(prevRect, lastMatrix, prevRect.startRow, prevRect.startCol);
    // Stop if we hit a blank row before the bottom of this probe chunk or reached sheet bottom
    if (lastChange.newRect.rows < lastMatrix.length || endRow >= MAX_ROW) {
      break;
    }
    chunkExtra *= 2;
  }
  return { change: lastChange, probeMatrix: lastMatrix };
}

function normalize2D(raw: unknown): unknown[][] {
  if (raw === null || raw === undefined) return [];
  if (Array.isArray(raw)) {
    if (raw.length === 0) return [];
    return Array.isArray(raw[0]) ? (raw as unknown[][]) : [raw];
  }
  return [[raw]];
}

function findSheetByName(wb: WpsWorkbookLike, name: string): any {
  const count = wb.Worksheets.Count;
  for (let i = 1; i <= count; i++) {
    const ws = wb.Worksheets.Item(i);
    if (ws && String(ws.Name).toLowerCase() === name.toLowerCase()) return ws;
  }
  return null;
}

function collectOccupiedRects(ws: any): CanvasRect[] {
  const rects: CanvasRect[] = [];
  try {
    const used = ws.UsedRange;
    if (used && typeof used.Width === 'number' && typeof used.Height === 'number') {
      rects.push({ leftPt: Number(used.Left ?? 0), topPt: Number(used.Top ?? 0), widthPt: used.Width, heightPt: used.Height });
    }
  } catch { /* ignore */ }
  try {
    const count = Number(ws.ChartObjects().Count ?? 0);
    for (let i = 1; i <= count; i++) {
      const co = ws.ChartObjects(i);
      rects.push({
        leftPt: Number(co.Left ?? 0),
        topPt: Number(co.Top ?? 0),
        widthPt: Number(co.Width ?? 0),
        heightPt: Number(co.Height ?? 0)
      });
    }
  } catch { /* ignore */ }
  return rects;
}

function getNumericColsForChart(chartType: string, totalCols: number): number[] {
  if (isM1WpsChartType(chartType)) return getM1NumericCols(chartType, totalCols);
  if (isM2WpsChartType(chartType)) return getM2NumericCols(chartType, totalCols);
  if (chartType === 'histogram') return [0];
  if (chartType === 'mekko') return totalCols >= 3 ? [1, 2] : [1];
  if (chartType === 'boxplot') {
    const cols: number[] = [];
    for (let c = 0; c < totalCols; c++) cols.push(c);
    return cols;
  }
  return totalCols >= 2 ? [1] : [0];
}

function buildAuxPayloadForChart(
  chartType: string,
  sanitized: SanitizedTableResult,
  sourceSheetName: string,
  sourceRect: GridRect,
  req?: CreateChartRequest,
  hasHeader = true
): {
  matrix: unknown[][];
  roles: SeriesRoleEntry[];
  refreshMode: 'liveFormula' | 'staticSnapshot';
  formulas?: string[][];
  boxPlan?: ReturnType<typeof calculateBoxplot>['value'];
  m1Payload?: M1WpsBuiltPayload;
  m2Payload?: M2WpsBuiltPayload;
  calcWarnings: string[];
} {
  if (isM1WpsChartType(chartType)) {
    const m1 = buildM1WpsPayload(chartType, sanitized, {
      spcMode: req?.spcMode,
      clampLclToZero: req?.clampLclToZero,
      includeMrChart: req?.includeMrChart,
      quadrantCrosshairMode: req?.quadrantCrosshairMode
    });
    return {
      matrix: m1.matrix,
      roles: m1.roles,
      refreshMode: m1.refreshMode,
      m1Payload: m1,
      calcWarnings: m1.calcWarnings
    };
  }

  if (isM2WpsChartType(chartType)) {
    const m2 = buildM2WpsPayload(chartType, sanitized, sourceSheetName, sourceRect, hasHeader, {
      stepMode: req?.stepMode,
      gaugeSegments: req?.gaugeSegments,
      panelSubtype: req?.panelSubtype,
      panelColumns: req?.panelColumns
    });
    return {
      matrix: m2.matrix,
      roles: m2.roles,
      refreshMode: m2.refreshMode,
      m2Payload: m2,
      calcWarnings: m2.calcWarnings
    };
  }

  if (chartType === 'histogram') {
    const dataRect: GridRect =
      sourceRect.rows > 1
        ? { startRow: sourceRect.startRow + 1, startCol: sourceRect.startCol, rows: sourceRect.rows - 1, cols: 1 }
        : sourceRect;
    const dataRangeA1 = formatA1Rect(dataRect);
    const vals = sanitized.cleanRows.map((r) => Number(r[0]));
    const hMode = req?.histBinMode === 'binWidth' ? 'binWidth' : req?.histBinMode === 'binCount' ? 'binCount' : 'autoScott';
    const res = calculateHistogram(vals, {
      sourceRangeRef: buildSheetRangeRef(sourceSheetName, dataRangeA1),
      mode: hMode,
      binWidth: req?.histBinWidth,
      binCount: req?.histBinCount
    });
    if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InsufficientSampleOrStat}] ${res.errorMessage ?? 'Histogram failed'}`);
    const matrix: unknown[][] = [
      ['分箱区间', '频数(COUNTIFS)'],
      ...res.value.bins.map((b) => [b.label, b.count])
    ];
    return {
      matrix,
      roles: res.seriesRoles,
      refreshMode: 'liveFormula',
      formulas: res.value.bins.map((b) => [b.countIfsFormula]),
      calcWarnings: res.warnings.map((w) => w.message)
    };
  }

  if (chartType === 'mekko') {
    const items = sanitized.cleanRows.map((r) => ({
      name: String(r[0] ?? ''),
      width: Number(r[1]),
      height: Number(r[2] ?? r[1])
    }));
    const res = calculateMekko(items);
    if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage ?? 'Mekko failed'}`);
    const matrix: unknown[][] = [
      ['', ...res.value.categories.map((c) => c.name)],
      ...res.value.matrixRows.map((row, idx) => [`${idx + 1}%`, ...row])
    ];
    return { matrix, roles: res.seriesRoles, refreshMode: 'staticSnapshot', calcWarnings: res.warnings.map((w) => w.message) };
  }

  if (chartType === 'rose') {
    const items = sanitized.cleanRows.map((r) => ({
      name: String(r[0] ?? ''),
      value: Number(r[1])
    }));
    const res = calculateRose(items, {
      scaling: req?.roseScaleMode === 'radius' ? 'radius' : 'area',
      totalVertices: 360
    });
    if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InvalidNumericOrDomainValue}] ${res.errorMessage ?? 'Rose failed'}`);
    const matrix: unknown[][] = [
      ['', ...res.value.sectors.map((s) => s.name)],
      ...res.value.vertices.map((v) => [
        v.label,
        ...res.value!.sectors.map((_, sIdx) => (sIdx === v.sectorIndex ? v.radius : 0))
      ])
    ];
    return { matrix, roles: res.seriesRoles, refreshMode: 'staticSnapshot', calcWarnings: res.warnings.map((w) => w.message) };
  }

  if (chartType === 'boxplot') {
    const groups = sanitized.headers.map((h, c) => ({
      name: h,
      values: sanitized.cleanRows.map((r) => Number(r[c]))
    }));
    const res = calculateBoxplot(groups, { quartileMode: req?.quartileMode === 'EXC' ? 'EXC' : 'INC' });
    if (!res.success || !res.value) throw new Error(`[${res.errorCode ?? ErrorCodes.InsufficientSampleOrStat}] ${res.errorMessage ?? 'Boxplot failed'}`);
    const bPlan = res.value;
    const matrix: unknown[][] = [
      ['分组', '底座(Q1)', '下箱体', '上箱体', '下须误差', '上须误差', '均值'],
      ...bPlan.groups.map((g) => [
        g.name,
        g.baseSpacer,
        g.lowerBoxHeight,
        g.upperBoxHeight,
        g.lowerWhiskerError,
        g.upperWhiskerError,
        g.mean - bPlan.baselineOffset
      ])
    ];
    return { matrix, roles: res.seriesRoles, refreshMode: 'staticSnapshot', boxPlan: bPlan, calcWarnings: res.warnings.map((w) => w.message) };
  }

  if (chartType !== 'bar_reverse') {
    throw new Error(`[${ErrorCodes.UnsupportedObjectType}] 当前图表类型「${chartType}」暂不支持自动刷新。`);
  }

  const sorted = [...sanitized.cleanRows].sort((a, b) => Number(b[1]) - Number(a[1]));
  const matrix: unknown[][] = [
    [sanitized.headers[0] ?? '类别', sanitized.headers[1] ?? '数值'],
    ...sorted.map((r) => [String(r[0] ?? ''), Number(r[1])])
  ];
  return {
    matrix,
    roles: [{ index: 1, role: 'primary' }],
    refreshMode: 'staticSnapshot',
    calcWarnings: []
  };
}

function bindSeriesToAux(
  chartObj: any,
  chartType: string,
  aux: WpsAuxPlacement,
  themeId: string,
  title: string,
  boxPlan?: ReturnType<typeof calculateBoxplot>['value'],
  m1Payload?: M1WpsBuiltPayload,
  m2Payload?: M2WpsBuiltPayload
): string[] {
  if (isM1WpsChartType(chartType) && m1Payload) {
    return bindM1WpsChart(chartObj, chartType, aux, m1Payload, themeId, title);
  }
  if (isM2WpsChartType(chartType) && m2Payload) {
    return bindM2WpsChart(chartObj, chartType, aux, m2Payload, themeId, title);
  }
  const ch = chartObj.Chart;
  const theme = getTheme(themeId);
  const ws = aux.sheet;
  const degradedFlags: string[] = [];

  if (chartType === 'rose') {
    ch.ChartType = XL_RADAR_FILLED;
    while (Number(ch.SeriesCollection().Count ?? 0) > 0) {
      ch.SeriesCollection(1).Delete();
    }
    const labelRange = ws.Range(ws.Cells.Item(aux.startRow + 1, aux.startCol), ws.Cells.Item(aux.startRow + aux.rows - 1, aux.startCol));
    for (let s = 0; s < aux.cols - 1; s++) {
      const ser = ch.SeriesCollection().NewSeries();
      ser.Name = ws.Cells.Item(aux.startRow, aux.startCol + 1 + s);
      ser.XValues = labelRange;
      ser.Values = ws.Range(
        ws.Cells.Item(aux.startRow + 1, aux.startCol + 1 + s),
        ws.Cells.Item(aux.startRow + aux.rows - 1, aux.startCol + 1 + s)
      );
      ser.Format.Fill.ForeColor.RGB = theme.seriesRgb[s % theme.seriesRgb.length];
      ser.Format.Line.Visible = 0;
    }
    applyWpsChartBaseStyle(ch, title, 13.5, true);
    styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
    try { ch.Axes(XL_VALUE).TickLabelPosition = -4142; } catch { /* ignore */ }
    return degradedFlags;
  }

  if (chartType === 'boxplot' && boxPlan) {
    while (Number(ch.SeriesCollection().Count ?? 0) > 0) {
      ch.SeriesCollection(1).Delete();
    }
    ch.ChartType = XL_COLUMN_STACKED;
    ch.SetSourceData(
      ws.Range(ws.Cells.Item(aux.startRow, aux.startCol), ws.Cells.Item(aux.startRow + boxPlan.groups.length, aux.startCol + 3)),
      XL_COLUMNS
    );
    ch.ChartGroups(1).GapWidth = 110;
    applyWpsChartBaseStyle(ch, title, 13.5, false);
    const yAxisTitle = boxPlan.baselineOffset !== 0 ? `观测值（已偏移 +${Math.abs(boxPlan.baselineOffset)}）` : '观测值';
    styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
    styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, axisTitle: yAxisTitle });

    const sBase = ch.SeriesCollection(1);
    sBase.Format.Fill.Visible = 0;
    sBase.Format.Line.Visible = 0;
    try {
      sBase.ErrorBar(
        XL_ERROR_BAR_DIR_Y,
        XL_ERROR_BAR_INCLUDE_MINUS,
        XL_ERROR_BAR_TYPE_CUSTOM,
        0,
        ws.Range(ws.Cells.Item(aux.startRow + 1, aux.startCol + 4), ws.Cells.Item(aux.startRow + boxPlan.groups.length, aux.startCol + 4))
      );
    } catch {
      degradedFlags.push('wpsStaticOrHelperErrorBar');
    }

    const sLow = ch.SeriesCollection(2);
    sLow.Format.Fill.ForeColor.RGB = theme.seriesRgb[0];
    const sHigh = ch.SeriesCollection(3);
    sHigh.Format.Fill.ForeColor.RGB = theme.seriesRgb[0];
    try {
      sHigh.ErrorBar(
        XL_ERROR_BAR_DIR_Y,
        XL_ERROR_BAR_INCLUDE_PLUS,
        XL_ERROR_BAR_TYPE_CUSTOM,
        ws.Range(ws.Cells.Item(aux.startRow + 1, aux.startCol + 5), ws.Cells.Item(aux.startRow + boxPlan.groups.length, aux.startCol + 5)),
        0
      );
    } catch {
      if (!degradedFlags.includes('wpsStaticOrHelperErrorBar')) degradedFlags.push('wpsStaticOrHelperErrorBar');
    }

    const sMean = ch.SeriesCollection().NewSeries();
    sMean.ChartType = XL_XY_SCATTER;
    sMean.Name = '均值';
    sMean.XValues = boxPlan.groups.map((_, idx) => idx + 1);
    sMean.Values = ws.Range(ws.Cells.Item(aux.startRow + 1, aux.startCol + 6), ws.Cells.Item(aux.startRow + boxPlan.groups.length, aux.startCol + 6));
    try { sMean.MarkerStyle = 2; sMean.MarkerSize = 7; } catch { /* ignore */ }

    const outX: number[] = [];
    const outY: number[] = [];
    boxPlan.groups.forEach((g, idx) => {
      g.outliers.forEach((ov) => {
        outX.push(idx + 1);
        outY.push(ov - boxPlan.baselineOffset);
      });
    });
    if (outX.length > 0) {
      const sOut = ch.SeriesCollection().NewSeries();
      sOut.ChartType = XL_XY_SCATTER;
      sOut.Name = '离群点';
      sOut.XValues = outX;
      sOut.Values = outY;
      try {
        sOut.MarkerStyle = 8;
        sOut.MarkerSize = 7;
        sOut.MarkerForegroundColor = theme.alertRgb;
        sOut.MarkerBackgroundColor = theme.alertRgb;
      } catch { /* ignore */ }
    }
    return degradedFlags;
  }

  const dataRng = ws.Range(
    ws.Cells.Item(aux.startRow, aux.startCol),
    ws.Cells.Item(aux.startRow + aux.rows - 1, aux.startCol + aux.cols - 1)
  );
  if (chartType === 'histogram') {
    ch.ChartType = XL_COLUMN_CLUSTERED;
    ch.SetSourceData(dataRng, XL_COLUMNS);
    ch.ChartGroups(1).GapWidth = 0;
    applyWpsChartBaseStyle(ch, title, 13.5, false);
    styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
    styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, numberFormat: '0' });
    ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = theme.seriesRgb[0];
    styleWpsDataLabels(ch.SeriesCollection(1), { numberFormat: '0', position: 2 });
  } else if (chartType === 'mekko') {
    ch.ChartType = XL_AREA_STACKED;
    ch.SetSourceData(dataRng, XL_COLUMNS);
    applyWpsChartBaseStyle(ch, title, 13.5, true);
    styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
    styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
  } else {
    ch.ChartType = XL_BAR_CLUSTERED;
    ch.SetSourceData(dataRng, XL_COLUMNS);
    ch.ChartGroups(1).GapWidth = 65;
    applyWpsChartBaseStyle(ch, title, 13.5, false);
    styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
    styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
    ch.Axes(XL_CATEGORY).ReversePlotOrder = true;
    ch.Axes(XL_VALUE).TickLabelPosition = 4;
    ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = theme.seriesRgb[0];
    styleWpsDataLabels(ch.SeriesCollection(1), { position: 2 });
  }
  return degradedFlags;
}

function tryGetWpsUsedRangeRect(sheet: any): GridRect | null {
  try {
    const used = sheet?.UsedRange;
    if (!used) return null;
    const startRow = Number(used.Row ?? 0);
    const startCol = Number(used.Column ?? 0);
    const rows = Number(used.Rows?.Count ?? 0);
    const cols = Number(used.Columns?.Count ?? 0);
    if (startRow > 0 && startCol > 0 && rows > 0 && cols > 0) {
      return { startRow, startCol, rows, cols };
    }
  } catch { /* ignore */ }
  return null;
}

function filterWpsHiddenRows(
  sheet: any,
  raw: unknown[][],
  startRow: number,
  hasHeader: boolean
): { filtered: unknown[][]; skipped: number; apiUnavailableWarning?: string } {
  if (raw.length === 0) return { filtered: raw, skipped: 0 };
  if (!sheet?.Rows) {
    return {
      filtered: raw,
      skipped: 0,
      apiUnavailableWarning: `[${ErrorCodes.BoundaryDegradationWarning}] 当前 WPS 环境未开放行隐藏状态 API，已默认包含全部行参与统计。`
    };
  }
  const kept: unknown[][] = [];
  let skipped = 0;
  let probeErrors = 0;
  for (let r = 0; r < raw.length; r++) {
    if (hasHeader && r === 0) {
      kept.push(raw[r]);
      continue;
    }
    let isHidden = false;
    try {
      const rowObj = typeof sheet.Rows.Item === 'function' ? sheet.Rows.Item(startRow + r) : sheet.Rows(startRow + r);
      if (rowObj == null || typeof rowObj.Hidden === 'undefined') probeErrors++;
      isHidden = rowObj?.Hidden === true;
    } catch {
      probeErrors++;
    }
    if (isHidden) skipped++;
    else kept.push(raw[r]);
  }
  const dataRows = hasHeader ? Math.max(0, raw.length - 1) : raw.length;
  const apiUnavailableWarning =
    dataRows > 0 && probeErrors >= dataRows
      ? `[${ErrorCodes.BoundaryDegradationWarning}] 当前 WPS 表格版本无法读取筛选隐藏行状态，已默认包含隐藏行计算。`
      : undefined;
  return skipped > 0
    ? { filtered: kept, skipped, apiUnavailableWarning }
    : { filtered: raw, skipped: 0, apiUnavailableWarning };
}

export function createWpsChartFromSelection(
  wb: WpsWorkbookLike,
  sheet: any,
  selectionRange: any,
  req: CreateChartRequest
): EngineActionResult {
  if (!selectionRange) {
    return { success: false, errorCode: ErrorCodes.EmptyOrInvalidSelection, message: '请先选中有效数据区域。' };
  }
  try {
    if (selectionRange.MergeCells === true || selectionRange.MergeCells === null) {
      return { success: false, errorCode: ErrorCodes.MergedCellsNotSupported, message: '选区包含合并单元格，请取消合并后重试。' };
    }
  } catch { /* ignore */ }

  let srcRect = parseA1Rect(String(selectionRange.Address ?? '')) ?? {
    startRow: Number(selectionRange.Row ?? 1),
    startCol: Number(selectionRange.Column ?? 1),
    rows: Number(selectionRange.Rows?.Count ?? 0),
    cols: Number(selectionRange.Columns?.Count ?? 0)
  };
  let effectiveSelection = selectionRange;
  const usedRect = tryGetWpsUsedRangeRect(sheet);
  if (usedRect && srcRect.rows > 0 && srcRect.cols > 0) {
    const clamped = clampSelectionToUsedRange(srcRect, usedRect);
    if (
      clamped.startRow !== srcRect.startRow ||
      clamped.startCol !== srcRect.startCol ||
      clamped.rows !== srcRect.rows ||
      clamped.cols !== srcRect.cols
    ) {
      srcRect = clamped;
      try {
        effectiveSelection = sheet.Range(
          sheet.Cells.Item(srcRect.startRow, srcRect.startCol),
          sheet.Cells.Item(srcRect.startRow + srcRect.rows - 1, srcRect.startCol + srcRect.cols - 1)
        );
      } catch { /* fallback to original selectionRange if mock doesn't support Range(c1,c2) */ }
    }
  }

  // §4.2 Step 4: Performance redline pre-check (IC-E007) BEFORE reading bulk .Value2
  const perf = checkPerformanceRedline(srcRect.rows, srcRect.cols);
  if (perf.exceeded) {
    const proceed = typeof req.confirmPerformanceLimit === 'function' ? req.confirmPerformanceLimit(perf.message) : false;
    if (!proceed) {
      return {
        success: false,
        errorCode: ErrorCodes.PerformanceLimitCancelled,
        message: '已取消超大规模选区绘制（超出 10,000 行或 20 系列性能红线，零副作用）。'
      };
    }
  }

  let raw = normalize2D(effectiveSelection.Value2);
  const totalCols = raw.length > 0 ? raw[0].length : 0;
  if (srcRect.rows <= 0 || srcRect.cols <= 0) {
    srcRect = { ...srcRect, rows: raw.length, cols: totalCols };
  }
  const chartDisplayName = getChartTerm(req.chartType)?.canonicalName ?? req.chartType;
  const minCols = getMinColsForChart(req.chartType);
  if (totalCols < minCols) {
    return {
      success: false,
      errorCode: ErrorCodes.EmptyOrInvalidSelection,
      message: `图表类型「${chartDisplayName}」至少需要 ${minCols} 列数据，当前仅选中 ${totalCols} 列。`
    };
  }
  const hasHeader = !((req.chartType === 'gauge' || req.chartType === 'waffle') && raw.length <= 1);
  let hiddenSkipped = 0;
  let hiddenDegradedWarning: string | undefined;
  if (req.includeHiddenRows === false) {
    const filtered = filterWpsHiddenRows(sheet, raw, srcRect.startRow, hasHeader);
    raw = filtered.filtered;
    hiddenSkipped = filtered.skipped;
    hiddenDegradedWarning = filtered.apiUnavailableWarning;
  }

  const sanitized = sanitizeTable(raw, {
    hasHeader,
    numericColumns: getNumericColsForChart(req.chartType, totalCols),
    minCleanRows: getMinCleanRowsForChart(req.chartType)
  });
  if (!sanitized.success) {
    return { success: false, errorCode: sanitized.errorCode, message: sanitized.errorMessage ?? '数据校验失败。' };
  }

  const sheetName = String(sheet.Name ?? '');
  const srcA1 = formatA1Rect(srcRect);
  const id = `IC_${req.chartType.toUpperCase()}_${Date.now()}`;
  const themeId = req.themeId ?? 'fluent_modern';
  const presetId = req.canvasPreset ?? 'standard_report';

  if (req.chartType === 'waffle') {
    return createWpsWaffleRangeVisual(
      wb,
      sheet,
      sanitized,
      id,
      themeId,
      req.auxMode ?? 'dedicatedSheet',
      req.title
    );
  }

  let payload;
  try {
    payload = buildAuxPayloadForChart(req.chartType, sanitized, sheetName, srcRect, req, hasHeader);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    const codeMatch = /^\[(IC-[A-Z]\d+)\]/.exec(msg);
    return { success: false, errorCode: codeMatch ? codeMatch[1] : ErrorCodes.InvalidNumericOrDomainValue, message: msg };
  }

  const auxSheet = req.auxMode === 'dedicatedSheet' ? getOrCreateWpsSheet(wb, '_InkCraft_Data') : sheet;
  const preferredCol = req.auxMode === 'dedicatedSheet' ? 1 : srcRect.startCol + srcRect.cols + 2;
  const aux = allocateAndWriteWpsAux(
    auxSheet,
    1,
    preferredCol,
    payload.matrix,
    req.chartType,
    payload.refreshMode === 'liveFormula' ? '实时公式' : '静态快照',
    id,
    req.auxMode === 'dedicatedSheet'
  );
  if (payload.formulas) {
    auxSheet.Range(
      auxSheet.Cells.Item(aux.startRow + 1, aux.startCol + 1),
      auxSheet.Cells.Item(aux.startRow + payload.formulas.length, aux.startCol + 1)
    ).Formula = payload.formulas;
  }
  if (payload.m2Payload?.formulaBlock) {
    const fb = payload.m2Payload.formulaBlock;
    const fRows = fb.formulas.length;
    const fCols = fRows > 0 ? fb.formulas[0].length : 0;
    if (fRows > 0 && fCols > 0) {
      auxSheet.Range(
        auxSheet.Cells.Item(aux.startRow + 1, aux.startCol + fb.startColOffset),
        auxSheet.Cells.Item(aux.startRow + fRows, aux.startCol + fb.startColOffset + fCols - 1)
      ).Formula = fb.formulas;
    }
  }

  if (req.chartType === 'panel' && payload.m2Payload?.panelPlan) {
    const panelOccupied = collectOccupiedRects(sheet);
    return createWpsPanelChartGroup(
      sheet,
      aux,
      payload.m2Payload,
      panelOccupied,
      {
        schemaVersion: 1,
        chartType: 'panel',
        sourceSheet: { name: sheetName },
        sourceRange: srcA1,
        auxMode: req.auxMode ?? 'sameSheetRight',
        auxSheet: { name: aux.sheetName },
        auxRange: aux.address,
        refreshMode: payload.refreshMode,
        seriesRoles: payload.roles,
        degradedFlags: [],
        params: {},
        sourceFingerprint: sanitized.fingerprint,
        sourceRows: srcRect.rows,
        sourceCols: srcRect.cols,
        themeId,
        canvasPreset: presetId
      },
      themeId,
      presetId
    );
  }

  const occupied = collectOccupiedRects(sheet);
  const slot = findCanvasSlot({ leftPt: 340, topPt: 16, widthPt: 480, heightPt: 300 }, occupied, presetId);
  const chartObj = sheet.ChartObjects().Add(slot.leftPt, slot.topPt, slot.widthPt, slot.heightPt);
  const titleText = req.title ?? `${sanitized.headers[1] ?? sanitized.headers[0] ?? '数据分析'}（墨语）`;
  let degradedFlags: string[] = [];
  try {
    degradedFlags = bindSeriesToAux(
      chartObj,
      req.chartType,
      aux,
      themeId,
      titleText,
      payload.boxPlan,
      payload.m1Payload,
      payload.m2Payload
    );
  } catch (err) {
    try { chartObj.Delete(); } catch { /* ignore */ }
    const writtenRect = parseA1Rect(aux.address);
    if (writtenRect) {
      try {
        auxSheet.Range(
          auxSheet.Cells.Item(writtenRect.startRow, writtenRect.startCol),
          auxSheet.Cells.Item(writtenRect.startRow + writtenRect.rows - 1, writtenRect.startCol + writtenRect.cols - 1)
        ).Clear();
      } catch { /* ignore */ }
    }
    return { success: false, errorCode: ErrorCodes.AuxWriteFailed, message: `建图失败已清理：${err instanceof Error ? err.message : String(err)}` };
  }

  const isSpcGroup = req.chartType === 'spc' && payload.m1Payload?.spcPlan?.includeMrChart === true;
  const groupId = isSpcGroup ? `IC_GRP_${id}` : undefined;
  const mrId = isSpcGroup ? `${id}_MR` : undefined;

  const meta: WpsMetadataPayload = {
    schemaVersion: 1,
    id,
    objectModel: isSpcGroup ? 'ChartGroup' : 'Chart',
    chartType: req.chartType,
    groupId,
    memberIds: isSpcGroup && mrId ? [id, mrId] : undefined,
    sourceSheet: { name: sheetName },
    sourceRange: srcA1,
    auxMode: req.auxMode ?? 'sameSheetRight',
    auxSheet: { name: aux.sheetName },
    auxRange: aux.address,
    refreshMode: payload.refreshMode,
    seriesRoles: payload.roles,
    degradedFlags,
    params: {
      spcMode: req.spcMode ?? 'IMR',
      clampLclToZero: Boolean(req.clampLclToZero),
      includeMrChart: Boolean(req.includeMrChart),
      quadrantCrosshairMode: req.quadrantCrosshairMode ?? 'mean',
      stepMode: req.stepMode ?? 'step-after'
    },
    sourceFingerprint: sanitized.fingerprint,
    sourceRows: srcRect.rows,
    sourceCols: srcRect.cols,
    themeId,
    canvasPreset: presetId
  };
  attachWpsChartMetadata(chartObj, meta);

  if (isSpcGroup && mrId && payload.m1Payload?.spcPlan) {
    const mrOccupied = collectOccupiedRects(sheet);
    const mrSlot = findCanvasSlot(
      { leftPt: slot.leftPt, topPt: slot.topPt + slot.heightPt + 14, widthPt: slot.widthPt, heightPt: Math.max(180, slot.heightPt * 0.65) },
      mrOccupied,
      presetId
    );
    const mrObj = sheet.ChartObjects().Add(mrSlot.leftPt, mrSlot.topPt, mrSlot.widthPt, Math.max(180, slot.heightPt * 0.65));
    bindWpsSpcMrSubchart(mrObj, aux, payload.m1Payload.spcPlan, themeId, titleText);
    attachWpsChartMetadata(mrObj, {
      ...meta,
      id: mrId,
      chartType: 'spc_mr',
      seriesRoles: [
        { index: 1, role: 'primary' },
        { index: 2, role: 'referenceLine' },
        { index: 3, role: 'referenceLine' },
        { index: 4, role: 'outlier' }
      ]
    });
  }

  const warnings = [
    ...(hiddenDegradedWarning ? [hiddenDegradedWarning] : []),
    ...(hiddenSkipped > 0 ? [`已按设置排除 ${hiddenSkipped} 行筛选/隐藏数据。`] : []),
    ...sanitized.warnings.map((w) => w.message),
    ...payload.calcWarnings
  ];
  return {
    success: true,
    message: `已生成「${chartDisplayName}」（${sanitized.cleanRows.length} 条有效数据，零遮挡落位）。`,
    warnings
  };
}

export function checkWpsChartDirty(wb: WpsWorkbookLike, chartObj: any): DirtyCheckResult {
  const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
  if (!meta || !meta.sourceSheet?.name || !meta.sourceRange) {
    return { isInkCraftChart: false, isDirty: false, addedRows: 0, removedRows: 0, summary: '非墨语受控图表' };
  }

  const srcSheet = findSheetByName(wb, meta.sourceSheet.name);
  const prevRect = parseA1Rect(meta.sourceRange);
  if (!srcSheet || !prevRect) {
    return { isInkCraftChart: true, isDirty: false, addedRows: 0, removedRows: 0, summary: '源工作表或区域不可用' };
  }

  const { change, probeMatrix } = probeContiguousSource(srcSheet, prevRect);

  if (change.status === 'EmptyDegenerate') {
    return { isInkCraftChart: true, isDirty: true, addedRows: 0, removedRows: change.removedRows, summary: '源数据区已清空' };
  }

  const activeSlice = probeMatrix.slice(0, change.newRect.rows);
  const sanitized = sanitizeTable(activeSlice, {
    hasHeader: true,
    numericColumns: getNumericColsForChart(meta.chartType, prevRect.cols),
    minCleanRows: 1
  });
  const fpChanged = Boolean(meta.sourceFingerprint) && sanitized.fingerprint !== meta.sourceFingerprint;
  const isDirty = change.status !== 'Unchanged' || fpChanged;

  let summary = '源数据同步最新';
  if (change.status === 'Expanded') summary = `源数据新增 +${change.addedRows} 行，建议刷新`;
  else if (change.status === 'Shrunk') summary = `源数据减少 -${change.removedRows} 行，建议刷新`;
  else if (fpChanged) summary = '源数据数值已变更，点击一键刷新';

  return {
    isInkCraftChart: true,
    isDirty,
    addedRows: change.addedRows,
    removedRows: change.removedRows,
    summary,
    proposedSourceRange: formatA1Rect(change.newRect)
  };
}

export function refreshWpsChart(wb: WpsWorkbookLike, chartObj: any): EngineActionResult {
  const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
  if (!meta || !meta.sourceSheet?.name || !meta.sourceRange) {
    return { success: false, errorCode: ErrorCodes.UnsupportedObjectType, message: '未检测到墨语图表元数据。' };
  }

  // Critical #1: Reject unsupported chart types & self-referential demo aux blocks before any mutation
  const lowerType = meta.chartType.toLowerCase();
  if (!SUPPORTED_REFRESH_TYPES.has(lowerType)) {
    if (lowerType === 'spc_mr') {
      return {
        success: false,
        errorCode: ErrorCodes.UnsupportedObjectType,
        message: '当前选中为 I-MR 移动极差副图，请选中对应的 I 控制图主图执行联动刷新。'
      };
    }
    if (lowerType === 'panel') {
      return {
        success: false,
        errorCode: ErrorCodes.UnsupportedObjectType,
        message: '面板图组暂不支持原地增删子图刷新，请选中最新数据区重新生成面板图组。'
      };
    }
    const termLabel = getChartTerm(meta.chartType)?.canonicalName ?? meta.chartType;
    return {
      success: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: `图表类型「${termLabel}」当前不支持自动增量刷新，已保持原图不变。`
    };
  }
  if (
    meta.auxSheet?.name &&
    meta.sourceSheet.name.toLowerCase() === meta.auxSheet.name.toLowerCase() &&
    meta.sourceRange.replace(/\$/g, '').toUpperCase() === meta.auxRange.replace(/\$/g, '').toUpperCase()
  ) {
    return {
      success: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: '该样板图无独立源数据区（源区与辅助区重合），已跳过刷新以保护图表结构。'
    };
  }

  const srcSheet = findSheetByName(wb, meta.sourceSheet.name);
  const auxSheet = findSheetByName(wb, meta.auxSheet?.name ?? meta.sourceSheet.name);
  const prevRect = parseA1Rect(meta.sourceRange);
  const curAuxRect = parseA1Rect(meta.auxRange);
  if (!srcSheet || !auxSheet || !prevRect || !curAuxRect) {
    return { success: false, errorCode: ErrorCodes.AuxWriteFailed, message: '源区域或辅助区域定位失败。' };
  }

  // 1. Chunked contiguous expansion/shrinkage probe + MergeCells guard BEFORE mutating anything!
  const { change, probeMatrix } = probeContiguousSource(srcSheet, prevRect);
  if (change.status === 'EmptyDegenerate') {
    return { success: false, errorCode: ErrorCodes.InsufficientSampleOrStat, message: '源数据区为空，已中止刷新并保留原图表完好。' };
  }

  try {
    const newRng = srcSheet.Range(
      srcSheet.Cells.Item(change.newRect.startRow, change.newRect.startCol),
      srcSheet.Cells.Item(change.newRect.startRow + change.newRect.rows - 1, change.newRect.startCol + change.newRect.cols - 1)
    );
    if (newRng.MergeCells === true || newRng.MergeCells === null) {
      return { success: false, errorCode: ErrorCodes.MergedCellsNotSupported, message: '源数据区包含合并单元格，已中止刷新并保留原图表完好。' };
    }
  } catch { /* ignore */ }

  const activeSlice = probeMatrix.slice(0, change.newRect.rows);
  const refreshHasHeader = !((meta.chartType === 'gauge' || meta.chartType === 'waffle') && activeSlice.length <= 1);
  const sanitized = sanitizeTable(activeSlice, {
    hasHeader: refreshHasHeader,
    numericColumns: getNumericColsForChart(meta.chartType, prevRect.cols),
    minCleanRows: getMinCleanRowsForChart(meta.chartType)
  });
  if (!sanitized.success) {
    return { success: false, errorCode: sanitized.errorCode, message: `${sanitized.errorMessage} 已保留原图表不受影响。` };
  }

  // 2. Capture user visual state (position, size, custom title, non-InkCraft AltText)
  const savedState = captureWpsChartState(chartObj);
  const newSrcA1 = formatA1Rect(change.newRect);
  const refreshReq: CreateChartRequest = {
    chartType: meta.chartType as SupportedChartType,
    spcMode: meta.params?.spcMode === 'ThreeSigma' ? 'ThreeSigma' : 'IMR',
    clampLclToZero: Boolean(meta.params?.clampLclToZero),
    includeMrChart: Boolean(meta.params?.includeMrChart),
    quadrantCrosshairMode: meta.params?.quadrantCrosshairMode === 'median' ? 'median' : 'mean',
    stepMode: meta.params?.stepMode === 'step-before' ? 'step-before' : 'step-after'
  };
  let payload;
  try {
    payload = buildAuxPayloadForChart(meta.chartType, sanitized, meta.sourceSheet.name, change.newRect, refreshReq, refreshHasHeader);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    const codeMatch = /^\[(IC-[A-Z]\d+)\]/.exec(msg);
    return { success: false, errorCode: codeMatch ? codeMatch[1] : ErrorCodes.InvalidNumericOrDomainValue, message: `${msg} 已保留原图表不受影响。` };
  }

  // 3. Transactional aux resize / relocate
  const tx = prepareTransactionalAuxUpdate(
    wb,
    auxSheet,
    curAuxRect,
    payload.matrix,
    meta.chartType,
    payload.refreshMode === 'liveFormula' ? '实时公式' : '静态快照',
    meta.id
  );

  try {
    if (payload.formulas) {
      tx.placement.sheet.Range(
        tx.placement.sheet.Cells.Item(tx.placement.startRow + 1, tx.placement.startCol + 1),
        tx.placement.sheet.Cells.Item(tx.placement.startRow + payload.formulas.length, tx.placement.startCol + 1)
      ).Formula = payload.formulas;
    }
    if (payload.m2Payload?.formulaBlock) {
      const fb = payload.m2Payload.formulaBlock;
      const fRows = fb.formulas.length;
      const fCols = fRows > 0 ? fb.formulas[0].length : 0;
      if (fRows > 0 && fCols > 0) {
        tx.placement.sheet.Range(
          tx.placement.sheet.Cells.Item(tx.placement.startRow + 1, tx.placement.startCol + fb.startColOffset),
          tx.placement.sheet.Cells.Item(tx.placement.startRow + fRows, tx.placement.startCol + fb.startColOffset + fCols - 1)
        ).Formula = fb.formulas;
      }
    }

    // 4. Rebind series BEFORE clearing tail / old aux block!
    const themeId = meta.themeId ?? 'fluent_modern';
    const degradedFlags = bindSeriesToAux(
      chartObj,
      meta.chartType,
      tx.placement,
      themeId,
      savedState.titleText || '数据分析图表',
      payload.boxPlan,
      payload.m1Payload,
      payload.m2Payload
    );
    restyleWpsChart(chartObj, { ...meta, seriesRoles: payload.roles }, themeId);

    // 5. Commit cleanup AFTER rebind succeeds
    tx.finalizeAfterRebind();

    // 6. Restore user bounds & title and persist updated metadata fingerprint
    restoreWpsChartState(chartObj, savedState);
    const updatedMeta: WpsMetadataPayload = {
      ...meta,
      sourceRange: newSrcA1,
      auxMode: tx.placement.sheetName.toLowerCase() === '_inkcraft_data' ? 'dedicatedSheet' : meta.auxMode,
      auxSheet: { name: tx.placement.sheetName },
      auxRange: tx.placement.address,
      refreshMode: payload.refreshMode,
      seriesRoles: payload.roles,
      degradedFlags,
      sourceFingerprint: sanitized.fingerprint,
      sourceRows: change.newRect.rows,
      sourceCols: change.newRect.cols
    };
    attachWpsChartMetadata(chartObj, updatedMeta);

    return {
      success: true,
      message: `图表已无损刷新（当前有效数据 ${sanitized.cleanRows.length} 行，范围 ${newSrcA1}）。`,
      warnings: [...sanitized.warnings.map((w) => w.message), ...payload.calcWarnings]
    };
  } catch (err) {
    tx.rollbackOnRebindError();
    return {
      success: false,
      errorCode: ErrorCodes.AuxWriteFailed,
      message: `刷新回滚：${err instanceof Error ? err.message : String(err)}`
    };
  }
}

export function deleteWpsManagedObjectOrGroup(
  wb: WpsWorkbookLike,
  sheet: any,
  chartObj: any
): EngineActionResult {
  const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
  if (!meta) {
    return { success: false, errorCode: ErrorCodes.NoSupportedObjectSelected, message: '当前图表非墨语受控对象，已跳过删除以防误删。' };
  }

  const targets: any[] = [];
  if (meta.groupId) {
    try {
      const count = Number(sheet.ChartObjects().Count ?? 0);
      for (let i = 1; i <= count; i++) {
        const item = sheet.ChartObjects(i);
        const m = extractWpsMetadata(String(item?.ShapeRange?.AlternativeText ?? ''));
        if (m?.groupId && m.groupId.toLowerCase() === meta.groupId.toLowerCase()) {
          targets.push(item);
        }
      }
    } catch { /* ignore */ }
  }
  if (targets.length === 0) targets.push(chartObj);

  let deleted = 0;
  for (const t of targets) {
    try { t.Delete(); deleted++; } catch { /* ignore */ }
  }

  if (meta.auxSheet?.name && meta.auxRange) {
    const sameAsSource =
      meta.sourceSheet?.name?.toLowerCase() === meta.auxSheet.name.toLowerCase() &&
      meta.sourceRange?.replace(/\$/g, '').toUpperCase() === meta.auxRange.replace(/\$/g, '').toUpperCase();
    if (!sameAsSource) {
      const auxSheet = findSheetByName(wb, meta.auxSheet.name);
      const auxRect = parseA1Rect(meta.auxRange);
      if (auxSheet && auxRect) {
        try {
          auxSheet.Range(
            auxSheet.Cells.Item(auxRect.startRow, auxRect.startCol),
            auxSheet.Cells.Item(auxRect.startRow + auxRect.rows - 1, auxRect.startCol + auxRect.cols - 1)
          ).Clear();
        } catch { /* ignore */ }
      }
    }
  }

  return {
    success: true,
    message: deleted > 1
      ? `已安全删除整组图表（共 ${deleted} 张）并清理对应辅助数据区。`
      : '已安全删除当前墨语图表并清理对应辅助数据区。'
  };
}

export function clearWpsRangeVisual(wb: any, rangeName: string): EngineActionResult {
  if (!rangeName || !rangeName.toLowerCase().startsWith('_inkcraft_range_')) {
    return { success: false, errorCode: ErrorCodes.NoSupportedObjectSelected, message: '仅允许清除墨语受控区域微图（_InkCraft_Range_*）。' };
  }
  try {
    const count = Number(wb?.Names?.Count ?? 0);
    for (let i = 1; i <= count; i++) {
      const nm = typeof wb.Names.Item === 'function' ? wb.Names.Item(i) : wb.Names(i);
      if (String(nm?.Name ?? '').toLowerCase() !== rangeName.toLowerCase()) continue;
      try {
        const rng = nm.RefersToRange;
        try { rng?.FormatConditions?.Delete?.(); } catch { /* ignore */ }
        rng?.Clear?.();
      } catch { /* ignore */ }
      nm.Delete();
      return { success: true, message: `已安全清除区域微图（${rangeName}）及其条件格式与命名区域。` };
    }
  } catch (err) {
    return { success: false, errorCode: ErrorCodes.AuxWriteFailed, message: `清除区域微图失败：${err instanceof Error ? err.message : String(err)}` };
  }
  return { success: false, errorCode: ErrorCodes.NoSupportedObjectSelected, message: `未找到命名区域「${rangeName}」。` };
}
