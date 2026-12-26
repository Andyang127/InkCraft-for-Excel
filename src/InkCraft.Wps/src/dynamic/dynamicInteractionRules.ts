import { ErrorCodes } from '../charts/types';
import type { GridRect } from '../data/dynamicRangeExpander';

const EXCEL_MAX_ROW = 1048576;

const ELIGIBLE_NA_BREAK_TYPES = new Set<number>([
  4,      // xlLine
  65,     // xlLineMarkers
  -4169,  // xlXYScatter
  72,     // xlXYScatterSmooth
  73,     // xlXYScatterSmoothNoMarkers
  74,     // xlXYScatterLines
  75      // xlXYScatterLinesNoMarkers
]);

export interface DynamicNameSpec {
  definedName: string;
  refersToFormula: string;
  columnLetter: string;
  isNumeric: boolean;
}

export interface NaBreakEligibility {
  isEligible: boolean;
  errorCode?: string;
  reason: string;
}

export interface ControlLinkPlan {
  metricNames: string[];
  defaultMetric: string;
  validationListFormula: string;
  controlCellAddress: string;
  rowCategoryFormulas: string[];
  rowValueFormulas: string[];
}

export function quoteSheetName(sheetName: string): string {
  const escaped = (sheetName ?? '').replace(/'/g, "''");
  return `'${escaped}'`;
}

export function tryParseSeriesSourceRange(seriesFormula?: string | null): { sheetName: string; a1Range: string } | null {
  if (!seriesFormula) return null;
  const re = /(?:'((?:[^']|'')+)'|([A-Za-z0-9_\u4e00-\u9fa5]+))!(\$?[A-Za-z]+\$?\d+:\$?[A-Za-z]+\$?\d+)/g;
  let last: RegExpExecArray | null = null;
  let m: RegExpExecArray | null;
  while ((m = re.exec(seriesFormula)) !== null) last = m;
  if (!last) return null;
  const sheetName = last[1] ? last[1].replace(/''/g, "'") : last[2];
  const a1Range = last[3];
  return sheetName && a1Range ? { sheetName, a1Range } : null;
}

export function columnIndexToLetter(colIndex: number): string {
  let n = Math.max(1, Math.floor(colIndex));
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

export function buildTableName(id: string): string {
  const cleaned = (id ?? '').replace(/[^A-Za-z0-9_]+/g, '_').replace(/^_+|_+$/g, '') || 'Data';
  return `InkCraft_Tbl_${cleaned}`;
}

export function buildSafeDefinedName(prefix: string, id: string, suffix: string): string {
  const cleanedId = (id ?? '').replace(/[^A-Za-z0-9_]+/g, '_').replace(/^_+|_+$/g, '') || '1';
  const cleanedSuffix = (suffix ?? '').replace(/[^A-Za-z0-9_]+/g, '_').replace(/^_+|_+$/g, '');
  return cleanedSuffix ? `${prefix}_${cleanedId}_${cleanedSuffix}` : `${prefix}_${cleanedId}`;
}

export function buildDynamicNameEntry(
  sheetName: string,
  startRow: number,
  colIndex: number,
  isNumeric: boolean,
  id: string
): DynamicNameSpec {
  const columnLetter = columnIndexToLetter(colIndex);
  const row = Math.max(1, Math.floor(startRow));
  const quoted = quoteSheetName(sheetName);
  const startCell = `${quoted}!$${columnLetter}$${row}`;
  const fullCol = `${quoted}!$${columnLetter}$${row}:$${columnLetter}$${EXCEL_MAX_ROW}`;
  const matchToken = isNumeric ? '9E+307' : 'REPT("z",255)';
  return {
    definedName: buildSafeDefinedName('_InkCraft_Dyn', id, columnLetter),
    refersToFormula: `=${startCell}:INDEX(${fullCol},MATCH(${matchToken},${fullCol}))`,
    columnLetter,
    isNumeric
  };
}

export function checkNaBreakEligibility(xlChartType: number, is3D: boolean): NaBreakEligibility {
  if (is3D || !ELIGIBLE_NA_BREAK_TYPES.has(xlChartType)) {
    return {
      isEligible: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      reason: '空值断点仅适用于二维非堆积折线图与 XY 散点图（柱形图、条形图、堆积图或 3D 图表会将 #N/A 绘制为 0）。'
    };
  }
  return {
    isEligible: true,
    reason: '符合二维折线图/散点图空值断点规范。'
  };
}

export function buildNaMirrorFormula(sourceCellRef: string, convertErrorsToNa: boolean): string {
  const errBranch = convertErrorsToNa ? 'NA()' : sourceCellRef;
  return `=IF(ISERROR(${sourceCellRef}),${errBranch},IF(OR(ISBLANK(${sourceCellRef}),${sourceCellRef}=""),NA(),${sourceCellRef}))`;
}

export function needsExcel2016NaGapWarning(hostMajorVersion: number, hostBuildNumber: number): boolean {
  if (hostMajorVersion <= 0) return false;
  if (hostMajorVersion < 16) return true;
  return hostMajorVersion === 16 && hostBuildNumber > 0 && hostBuildNumber < 10827;
}

export function buildControlLinkPlan(
  sourceSheetName: string,
  sourceRect: GridRect,
  headers: string[],
  auxSheetName: string,
  auxStartRow: number,
  auxStartCol: number
): ControlLinkPlan {
  if (sourceRect.cols < 3 || sourceRect.rows < 2) {
    throw new Error(`[${ErrorCodes.EmptyOrInvalidSelection}] 控件联动至少需要 3 列（1 列分类 + 2 列及以上指标）且包含表头与数据行。`);
  }

  const metricCount = sourceRect.cols - 1;
  const metricNames: string[] = [];
  for (let i = 0; i < metricCount; i++) {
    const h = (headers[i + 1] ?? '').trim();
    metricNames.push(h || `指标${i + 1}`);
  }
  const defaultMetric = metricNames[0];

  const srcQuoted = quoteSheetName(sourceSheetName);
  const auxQuoted = quoteSheetName(auxSheetName);
  const catCol = columnIndexToLetter(sourceRect.startCol);
  const firstMetricCol = columnIndexToLetter(sourceRect.startCol + 1);
  const lastMetricCol = columnIndexToLetter(sourceRect.startCol + sourceRect.cols - 1);

  const headerRow = sourceRect.startRow;
  const headerRange = `${srcQuoted}!$${firstMetricCol}$${headerRow}:$${lastMetricCol}$${headerRow}`;
  const validationListFormula = `=${headerRange}`;
  const ctrlCol = columnIndexToLetter(auxStartCol + 1);
  const controlCellAddress = `${auxQuoted}!$${ctrlCol}$${auxStartRow}`;

  const rowCategoryFormulas: string[] = [];
  const rowValueFormulas: string[] = [];
  const dataRows = sourceRect.rows - 1;
  for (let r = 0; r < dataRows; r++) {
    const srcRow = sourceRect.startRow + 1 + r;
    rowCategoryFormulas.push(`=${srcQuoted}!${catCol}${srcRow}`);
    const rowMetricsRange = `${srcQuoted}!$${firstMetricCol}${srcRow}:$${lastMetricCol}${srcRow}`;
    rowValueFormulas.push(`=INDEX(${rowMetricsRange},1,MATCH(${controlCellAddress},${headerRange},0))`);
  }

  return {
    metricNames,
    defaultMetric,
    validationListFormula,
    controlCellAddress,
    rowCategoryFormulas,
    rowValueFormulas
  };
}
