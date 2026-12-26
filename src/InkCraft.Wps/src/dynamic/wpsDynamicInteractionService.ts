import { ErrorCodes } from '../charts/types';
import { isBlankCell } from '../data/dataSanitizer';
import { clampSelectionToUsedRange, type GridRect } from '../data/dynamicRangeExpander';
import type { EngineActionResult } from '../engine/wpsChartRefreshEngine';
import { formatA1Rect, parseA1Rect } from '../engine/wpsTransactionalAuxManager';
import { findCanvasSlot, type CanvasRect } from '../layout/canvasLayoutEngine';
import {
  allocateAndWriteWpsAux,
  attachWpsChartMetadata,
  extractWpsMetadata,
  getOrCreateWpsSheet,
  rgb,
  type WpsWorkbookLike
} from '../poc2/wpsAuxWriter';
import { getTheme } from '../styling/themeRegistry';
import { applyWpsChartBaseStyle, styleWpsAxis, styleWpsDataLabels } from '../styling/wpsChartThemeStyler';
import {
  buildControlLinkPlan,
  buildDynamicNameEntry,
  buildNaMirrorFormula,
  buildTableName,
  checkNaBreakEligibility,
  columnIndexToLetter,
  needsExcel2016NaGapWarning,
  quoteSheetName,
  tryParseSeriesSourceRange
} from './dynamicInteractionRules';

const XL_SRC_RANGE = 1;
const XL_YES = 1;
const XL_VALIDATE_LIST = 3;
const XL_VALID_ALERT_STOP = 1;
const XL_BETWEEN = 1;
const XL_COLUMN_CLUSTERED = 51;
const XL_COLUMNS = 2;
const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_PRIMARY = 1;
const XL_NOT_PLOTTED = 1;

function normalize2D(raw: unknown): unknown[][] {
  if (raw === null || raw === undefined) return [];
  if (Array.isArray(raw)) {
    if (raw.length === 0) return [];
    return Array.isArray(raw[0]) ? (raw as unknown[][]) : [raw];
  }
  return [[raw]];
}

function tryGetUsedRect(sheet: any): GridRect | null {
  try {
    const used = sheet?.UsedRange;
    if (!used) return null;
    const startRow = Number(used.Row ?? 0);
    const startCol = Number(used.Column ?? 0);
    const rows = Number(used.Rows?.Count ?? 0);
    const cols = Number(used.Columns?.Count ?? 0);
    return startRow > 0 && startCol > 0 && rows > 0 && cols > 0 ? { startRow, startCol, rows, cols } : null;
  } catch {
    return null;
  }
}

function resolveTargetRange(
  sheet: any,
  selectionRange: any,
  activeChartObj?: any
): { range: any; rect: GridRect } | null {
  if (selectionRange) {
    const parsed = parseA1Rect(String(selectionRange.Address ?? ''));
    if (parsed) {
      const used = tryGetUsedRect(sheet);
      const rect = used ? clampSelectionToUsedRange(parsed, used) : parsed;
      const range =
        rect.rows === parsed.rows && rect.cols === parsed.cols
          ? selectionRange
          : sheet.Range(
              sheet.Cells.Item(rect.startRow, rect.startCol),
              sheet.Cells.Item(rect.startRow + rect.rows - 1, rect.startCol + rect.cols - 1)
            );
      return { range, rect };
    }
  }
  if (activeChartObj) {
    const meta = extractWpsMetadata(String(activeChartObj?.ShapeRange?.AlternativeText ?? ''));
    if (meta?.sourceRange) {
      const rect = parseA1Rect(meta.sourceRange);
      if (rect) {
        const range = sheet.Range(
          sheet.Cells.Item(rect.startRow, rect.startCol),
          sheet.Cells.Item(rect.startRow + rect.rows - 1, rect.startCol + rect.cols - 1)
        );
        return { range, rect };
      }
    }
    try {
      const formula = String(activeChartObj?.Chart?.SeriesCollection?.(1)?.Formula ?? '');
      const parsed = tryParseSeriesSourceRange(formula);
      if (parsed) {
        const curRegion = sheet.Range(parsed.a1Range)?.CurrentRegion ?? sheet.Range(parsed.a1Range);
        const rect = parseA1Rect(String(curRegion?.Address ?? parsed.a1Range));
        if (rect) return { range: curRegion, rect };
      }
    } catch { /* ignore */ }
  }
  return null;
}

function findContainingListObject(sheet: any, row: number, col: number): { name: string; rows: number; cols: number } | null {
  try {
    const count = Number(sheet?.ListObjects?.Count ?? 0);
    for (let i = 1; i <= count; i++) {
      const lo = typeof sheet.ListObjects.Item === 'function' ? sheet.ListObjects.Item(i) : sheet.ListObjects(i);
      const r = lo?.Range;
      if (!r) continue;
      const r1 = Number(r.Row ?? 0);
      const c1 = Number(r.Column ?? 0);
      const rows = Number(r.Rows?.Count ?? 0);
      const cols = Number(r.Columns?.Count ?? 0);
      if (row >= r1 && row <= r1 + rows - 1 && col >= c1 && col <= c1 + cols - 1) {
        return { name: String(lo.Name ?? `Table${i}`), rows, cols };
      }
    }
  } catch { /* ignore */ }
  return null;
}

function detectNumericColumn(grid: unknown[][], colOffset: number, startRowOffset: number): boolean {
  let numCount = 0;
  let nonBlank = 0;
  for (let r = startRowOffset; r < grid.length; r++) {
    const v = grid[r]?.[colOffset];
    if (isBlankCell(v)) continue;
    nonBlank++;
    if (typeof v === 'number' && Number.isFinite(v)) numCount++;
  }
  return nonBlank > 0 && numCount * 2 >= nonBlank;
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

export function bindWpsTable(
  _wb: WpsWorkbookLike,
  sheet: any,
  selectionRange: any,
  activeChartObj?: any
): EngineActionResult {
  if (sheet?.ProtectContents === true) {
    return { success: false, errorCode: ErrorCodes.WorksheetProtected, message: '当前工作表处于保护状态，无法创建超级表。' };
  }
  const resolved = resolveTargetRange(sheet, selectionRange, activeChartObj);
  if (!resolved || resolved.rect.rows < 2 || resolved.rect.cols < 2) {
    return {
      success: false,
      errorCode: ErrorCodes.EmptyOrInvalidSelection,
      message: '请先选中至少 2 行 × 2 列的连续数据区域（含表头），或选中墨语受控图表。'
    };
  }
  if (resolved.range.MergeCells === true || resolved.range.MergeCells === null) {
    return { success: false, errorCode: ErrorCodes.MergedCellsNotSupported, message: '选区包含合并单元格，无法转换为超级表，请取消合并后重试。' };
  }

  const existing = findContainingListObject(sheet, resolved.rect.startRow, resolved.rect.startCol);
  if (existing) {
    return {
      success: true,
      message: `当前区域已属于超级表「${existing.name}」（${existing.rows} 行 × ${existing.cols} 列），已直接复用，新增行时墨语图表将自动扩展联动。`
    };
  }

  try {
    const lo = sheet.ListObjects.Add(XL_SRC_RANGE, resolved.range, undefined, XL_YES);
    const desiredName = buildTableName(String(Date.now()).slice(-6));
    try { lo.Name = desiredName; } catch { /* keep default */ }
    const finalName = String(lo?.Name ?? desiredName);
    let rebound = false;
    if (activeChartObj && lo?.Range) {
      try {
        activeChartObj.Chart.SetSourceData(lo.Range);
        rebound = true;
      } catch { /* preserve original chart on error */ }
    }
    return {
      success: true,
      message: rebound
        ? `已将图表源数据转换为超级表「${finalName}」（${resolved.rect.rows} 行 × ${resolved.rect.cols} 列）并自动重绑图表数据源。`
        : `已成功将数据区转换为超级表「${finalName}」（${resolved.rect.rows} 行 × ${resolved.rect.cols} 列），后续底部追加数据将自动纳入图表范围。`
    };
  } catch (err) {
    return {
      success: false,
      errorCode: ErrorCodes.AuxWriteFailed,
      message: `转换超级表失败：${err instanceof Error ? err.message : String(err)}`
    };
  }
}

export function createWpsDynamicNames(
  wb: WpsWorkbookLike,
  sheet: any,
  selectionRange: any
): EngineActionResult {
  if (sheet?.ProtectContents === true) {
    return { success: false, errorCode: ErrorCodes.WorksheetProtected, message: '当前工作表处于保护状态，无法写入动态名称。' };
  }
  const resolved = resolveTargetRange(sheet, selectionRange);
  if (!resolved || resolved.rect.rows < 2 || resolved.rect.cols < 1) {
    return { success: false, errorCode: ErrorCodes.EmptyOrInvalidSelection, message: '请先选中包含表头与数据的连续区域。' };
  }
  if (resolved.range.MergeCells === true || resolved.range.MergeCells === null) {
    return { success: false, errorCode: ErrorCodes.MergedCellsNotSupported, message: '选区包含合并单元格，请取消合并后重试。' };
  }

  const rawGrid = normalize2D(resolved.range.Value2);
  const sheetName = String(sheet.Name ?? 'Sheet1');
  const id = String(Date.now()).slice(-6);
  const created: any[] = [];
  const names: string[] = [];

  try {
    const nameContainer = sheet.Names && typeof sheet.Names.Add === 'function' ? sheet.Names : wb.Names;
    for (let c = 0; c < resolved.rect.cols; c++) {
      const isNumeric = detectNumericColumn(rawGrid, c, 1);
      const spec = buildDynamicNameEntry(sheetName, resolved.rect.startRow + 1, resolved.rect.startCol + c, isNumeric, id);
      const added = nameContainer.Add(spec.definedName, spec.refersToFormula);
      created.push(added);
      names.push(spec.definedName);
    }
    return {
      success: true,
      message: `已创建 ${names.length} 个非易失 INDEX+MATCH 动态名称：${names.join('、')}（新增行自动扩展，不含易失 OFFSET）。`
    };
  } catch (err) {
    for (const item of created) {
      try { item?.Delete?.(); } catch { /* ignore */ }
    }
    return {
      success: false,
      errorCode: ErrorCodes.AuxWriteFailed,
      message: `创建动态名称失败并已回滚：${err instanceof Error ? err.message : String(err)}`
    };
  }
}

export function createWpsControlLinkedChart(
  wb: WpsWorkbookLike,
  sheet: any,
  selectionRange: any,
  themeId = 'fluent_modern',
  canvasPreset = 'standard_report',
  auxMode: 'dedicatedSheet' | 'sameSheetRight' = 'sameSheetRight',
  activeChartObj?: any
): EngineActionResult {
  if (sheet?.ProtectContents === true) {
    return { success: false, errorCode: ErrorCodes.WorksheetProtected, message: '当前工作表处于保护状态，无法创建控件联动图表。' };
  }
  const resolved = resolveTargetRange(sheet, selectionRange, activeChartObj);
  if (!resolved || resolved.rect.cols < 3 || resolved.rect.rows < 2) {
    return {
      success: false,
      errorCode: ErrorCodes.EmptyOrInvalidSelection,
      message: '控件联动至少需要 3 列（1 列分类 + 2 列及以上指标）且包含表头与数据行。'
    };
  }
  if (resolved.range.MergeCells === true || resolved.range.MergeCells === null) {
    return { success: false, errorCode: ErrorCodes.MergedCellsNotSupported, message: '选区包含合并单元格，请取消合并后重试。' };
  }

  const rawGrid = normalize2D(resolved.range.Value2);
  const headers = (rawGrid[0] ?? []).map((v, i) => String(v ?? '').trim() || `列${i + 1}`);
  const sheetName = String(sheet.Name ?? 'Sheet1');
  const id = `IC_CTRL_${Date.now()}`;
  const useDedicated = auxMode === 'dedicatedSheet';
  const auxSheet = useDedicated ? getOrCreateWpsSheet(wb, '_InkCraft_Data') : sheet;
  const preferredCol = useDedicated ? 1 : resolved.rect.startCol + resolved.rect.cols + 2;

  const dataRows = resolved.rect.rows - 1;
  const placeholder: unknown[][] = [
    ['切换指标', headers[1] || '指标1'],
    [headers[0] || '类别', headers[1] || '指标1']
  ];
  for (let r = 0; r < dataRows; r++) {
    placeholder.push([rawGrid[r + 1]?.[0] ?? '', rawGrid[r + 1]?.[1] ?? 0]);
  }

  const aux = allocateAndWriteWpsAux(auxSheet, 1, preferredCol, placeholder, 'control_link', '实时公式', id, useDedicated);
  const plan = buildControlLinkPlan(sheetName, resolved.rect, headers, aux.sheetName, aux.startRow, aux.startCol);

  const ctrlCell = auxSheet.Cells.Item(aux.startRow, aux.startCol + 1);
  ctrlCell.Value2 = plan.defaultMetric;
  try {
    ctrlCell.Validation.Delete();
    ctrlCell.Validation.Add(XL_VALIDATE_LIST, XL_VALID_ALERT_STOP, XL_BETWEEN, plan.validationListFormula);
    ctrlCell.Interior.Color = rgb(0xed, 0xf5, 0xfc);
    ctrlCell.Font.Bold = true;
    ctrlCell.Font.Color = rgb(0x15, 0x65, 0xb0);
  } catch { /* ignore */ }

  auxSheet.Cells.Item(aux.startRow + 1, aux.startCol + 1).Formula = `=${plan.controlCellAddress}`;
  const formulaRows: string[][] = [];
  for (let r = 0; r < dataRows; r++) {
    formulaRows.push([plan.rowCategoryFormulas[r], plan.rowValueFormulas[r]]);
  }
  auxSheet.Range(
    auxSheet.Cells.Item(aux.startRow + 2, aux.startCol),
    auxSheet.Cells.Item(aux.startRow + 1 + dataRows, aux.startCol + 1)
  ).Formula = formulaRows;

  const dataRng = auxSheet.Range(
    auxSheet.Cells.Item(aux.startRow + 1, aux.startCol),
    auxSheet.Cells.Item(aux.startRow + 1 + dataRows, aux.startCol + 1)
  );
  if (activeChartObj) {
    try {
      activeChartObj.Chart.SetSourceData(dataRng, XL_COLUMNS);
      return {
        success: true,
        message: `已为当前选中图表追加「控件联动」（支持 ${plan.metricNames.length} 项指标切换）。点击单元格 ${plan.controlCellAddress} 下拉箭头即可实时切换指标。`
      };
    } catch { /* fall through to creating fresh linked chart */ }
  }

  const occupied = collectOccupiedRects(sheet);
  const slot = findCanvasSlot({ leftPt: 340, topPt: 16, widthPt: 480, heightPt: 300 }, occupied, canvasPreset);
  const chartObj = sheet.ChartObjects().Add(slot.leftPt, slot.topPt, slot.widthPt, slot.heightPt);
  const ch = chartObj.Chart;
  const theme = getTheme(themeId);
  ch.ChartType = XL_COLUMN_CLUSTERED;
  ch.SetSourceData(dataRng, XL_COLUMNS);
  applyWpsChartBaseStyle(ch, '指标动态联动对比（下拉切换）', 13.5, false);
  styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
  styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
  try {
    ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = theme.seriesRgb[0];
    styleWpsDataLabels(ch.SeriesCollection(1), { position: 2 });
  } catch { /* ignore */ }

  attachWpsChartMetadata(chartObj, {
    schemaVersion: 1,
    id,
    objectModel: 'Chart',
    chartType: 'control_link',
    sourceSheet: { name: sheetName },
    sourceRange: formatA1Rect(resolved.rect),
    auxMode: useDedicated ? 'dedicatedSheet' : 'sameSheetRight',
    auxSheet: { name: aux.sheetName },
    auxRange: aux.address,
    refreshMode: 'liveFormula',
    seriesRoles: [{ index: 1, role: 'primary' }],
    degradedFlags: ['wpsDataValidationDropdown'],
    themeId,
    canvasPreset
  });

  return {
    success: true,
    message: `已生成「控件联动」图表（支持 ${plan.metricNames.length} 项指标切换）。点击单元格 ${plan.controlCellAddress} 下拉箭头即可实时切换展示指标。`
  };
}

export function applyWpsNaBreakMirror(
  _wb: WpsWorkbookLike,
  sheet: any,
  selectionRange: any,
  activeChartObj: any,
  convertErrorsToNa: boolean,
  hostMajorVersion = 16,
  hostBuildNumber = 0,
  rebindActiveChart = false
): EngineActionResult {
  if (sheet?.ProtectContents === true) {
    return { success: false, errorCode: ErrorCodes.WorksheetProtected, message: '当前工作表处于保护状态，无法生成空值断点镜像列。' };
  }

  if (activeChartObj) {
    const ct = Number(activeChartObj?.Chart?.ChartType ?? 0);
    const is3D = [-4101, -4100, -4102, 54, 55, 56, 60, 61, 62].includes(ct);
    const elig = checkNaBreakEligibility(ct, is3D);
    if (!elig.isEligible) {
      return { success: false, errorCode: elig.errorCode, message: elig.reason };
    }
  }

  const resolved = resolveTargetRange(sheet, selectionRange, activeChartObj);
  if (!resolved || resolved.rect.rows < 2) {
    return {
      success: false,
      errorCode: ErrorCodes.EmptyOrInvalidSelection,
      message: '请先选中待防跌零处理的数据列（至少 2 行），或选中包含墨语元数据的二维折线/散点图。'
    };
  }
  if (resolved.range.MergeCells === true || resolved.range.MergeCells === null) {
    return { success: false, errorCode: ErrorCodes.MergedCellsNotSupported, message: '选区包含合并单元格，请取消合并后重试。' };
  }

  const rawGrid = normalize2D(resolved.range.Value2);
  const sheetName = String(sheet.Name ?? 'Sheet1');
  const srcQuoted = quoteSheetName(sheetName);
  const id = String(Date.now()).slice(-6);
  const mirrorRows = resolved.rect.rows;
  const mirrorCols = resolved.rect.cols;

  const seed: unknown[][] = [];
  const headerRow: string[] = [];
  for (let c = 0; c < mirrorCols; c++) {
    const h = String(rawGrid[0]?.[c] ?? '').trim() || `列${c + 1}`;
    headerRow.push(`${h}_断点镜像`);
  }
  seed.push(headerRow);
  for (let r = 1; r < mirrorRows; r++) {
    seed.push(new Array(mirrorCols).fill(''));
  }

  const aux = allocateAndWriteWpsAux(
    sheet,
    resolved.rect.startRow > 1 ? resolved.rect.startRow - 1 : 1,
    resolved.rect.startCol + resolved.rect.cols + 2,
    seed,
    `_InkCraft_Mirror_${id}`,
    '实时公式',
    id,
    false
  );

  const formulaMatrix: string[][] = [];
  for (let r = 1; r < mirrorRows; r++) {
    const rowFormulas: string[] = [];
    for (let c = 0; c < mirrorCols; c++) {
      const colLetter = columnIndexToLetter(resolved.rect.startCol + c);
      const cellRef = `${srcQuoted}!${colLetter}${resolved.rect.startRow + r}`;
      rowFormulas.push(c === 0 && mirrorCols >= 2 ? `=${cellRef}` : buildNaMirrorFormula(cellRef, convertErrorsToNa));
    }
    formulaMatrix.push(rowFormulas);
  }
  sheet.Range(
    sheet.Cells.Item(aux.startRow + 1, aux.startCol),
    sheet.Cells.Item(aux.startRow + mirrorRows - 1, aux.startCol + mirrorCols - 1)
  ).Formula = formulaMatrix;

  let rebound = false;
  if (activeChartObj) {
    try { activeChartObj.Chart.DisplayBlanksAs = XL_NOT_PLOTTED; } catch { /* ignore */ }
    if (rebindActiveChart) {
      try {
        const mirrorRng = sheet.Range(
          sheet.Cells.Item(aux.startRow, aux.startCol),
          sheet.Cells.Item(aux.startRow + mirrorRows - 1, aux.startCol + mirrorCols - 1)
        );
        activeChartObj.Chart.SetSourceData(mirrorRng, XL_COLUMNS);
        rebound = true;
      } catch { /* preserve original chart on error */ }
    }
  }

  const warnings: string[] = [];
  if (needsExcel2016NaGapWarning(hostMajorVersion, hostBuildNumber)) {
    warnings.push(`[${ErrorCodes.BoundaryDegradationWarning}] 检测到旧版宿主：折线/散点图对 #N/A 仅支持防跌零直线桥接，无法显示空白断口。`);
  }

  return {
    success: true,
    message: rebound
      ? `已在右侧安全留白区生成非破坏性空值断点镜像区（${aux.address}）并将当前图表切换至镜像列（原数据与公式零修改）。`
      : `已在右侧安全留白区生成非破坏性空值断点镜像区（${aux.address}，原数据与公式零修改）。`,
    warnings
  };
}
