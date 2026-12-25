import { ErrorCodes, type ChartWarning } from '../charts/types';

export interface SanitizeOptions {
  hasHeader?: boolean;
  numericColumns?: number[];
  minCleanRows?: number;
  hiddenRows?: boolean[];
}

export interface SanitizedTableResult {
  success: boolean;
  errorCode?: string;
  errorMessage?: string;
  headers: string[];
  cleanRows: unknown[][];
  droppedRowIndices: number[];
  errorCellCount: number;
  textInNumericCount: number;
  hiddenSkippedCount: number;
  fingerprint: string;
  warnings: ChartWarning[];
}

const EXCEL_ERROR_TOKENS = new Set([
  '#N/A',
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#NUM!',
  '#NULL!',
  '#GETTING_DATA'
]);

export function isExcelError(cell: unknown): boolean {
  if (cell === null || cell === undefined) return false;
  if (typeof cell === 'number' && Number.isInteger(cell) && cell <= -2146826200) return true;
  if (typeof cell === 'string') {
    return EXCEL_ERROR_TOKENS.has(cell.trim().toUpperCase());
  }
  return false;
}

export function isBlankCell(cell: unknown): boolean {
  if (cell === null || cell === undefined) return true;
  if (typeof cell === 'string') return cell.trim().length === 0;
  return false;
}

const VALID_NUMBER_RE = /^[+-]?(\d+|\d{1,3}(,\d{3})+)(\.\d+)?([eE][+-]?\d+)?$/;

export function tryParseFiniteNumber(cell: unknown): number | null {
  if (cell === null || cell === undefined || isExcelError(cell)) return null;
  if (typeof cell === 'number') {
    if (!Number.isFinite(cell)) return null;
    return cell === 0 ? 0 : cell;
  }
  if (typeof cell === 'string') {
    const trimmed = cell.trim();
    if (!trimmed || !VALID_NUMBER_RE.test(trimmed)) return null;
    const n = Number(trimmed.replace(/,/g, ''));
    if (!Number.isFinite(n)) return null;
    return n === 0 ? 0 : n;
  }
  return null;
}

function isRowBlank(row: unknown[]): boolean {
  if (!row || row.length === 0) return true;
  return row.every((c) => isBlankCell(c));
}

export function formatCanonicalNumber(num: number): string {
  if (num === 0) return '0';
  const exp = num.toExponential(12);
  const [mantissa, expPart] = exp.split('e');
  const cleanMantissa = mantissa.replace(/\.?0+$/, '');
  const sign = expPart[0] === '-' ? '-' : '+';
  const digits = String(parseInt(expPart.slice(1), 10));
  return `${cleanMantissa}E${sign}${digits}`;
}

export function computeGridFingerprint(rawGrid: unknown[][], maxRows?: number): string {
  const rows = Math.min(rawGrid.length, maxRows ?? rawGrid.length);
  const cols = rows > 0 ? rawGrid[0].length : 0;

  let text = `${rows}x${cols}\n`;
  for (let r = 0; r < rows; r++) {
    const row = rawGrid[r] ?? [];
    for (let c = 0; c < cols; c++) {
      if (c > 0) text += '\t';
      const cell = row[c];
      if (isBlankCell(cell)) continue;
      const num = tryParseFiniteNumber(cell);
      if (num !== null) {
        text += formatCanonicalNumber(num);
      } else {
        text += String(cell).trim();
      }
    }
    text += '\n';
  }

  const bytes = new TextEncoder().encode(text);
  let hash = 0xcbf29ce484222325n;
  const prime = 0x100000001b3n;
  const mask = 0xffffffffffffffffn;
  for (let i = 0; i < bytes.length; i++) {
    hash ^= BigInt(bytes[i]);
    hash = (hash * prime) & mask;
  }
  return hash.toString(16).padStart(16, '0');
}

export function sanitizeTable(rawGrid: unknown[][], options: SanitizeOptions = {}): SanitizedTableResult {
  const hasHeader = options.hasHeader ?? true;
  const numericSet = new Set(options.numericColumns ?? []);
  const minCleanRows = options.minCleanRows ?? 2;

  const result: SanitizedTableResult = {
    success: false,
    headers: [],
    cleanRows: [],
    droppedRowIndices: [],
    errorCellCount: 0,
    textInNumericCount: 0,
    hiddenSkippedCount: 0,
    fingerprint: '',
    warnings: []
  };

  if (!rawGrid || rawGrid.length === 0 || !rawGrid[0] || rawGrid[0].length === 0) {
    result.errorCode = ErrorCodes.EmptyOrInvalidSelection;
    result.errorMessage = '选区为空，无法解析有效数据。';
    return result;
  }

  const totalCols = rawGrid[0].length;
  let effectiveRows = rawGrid.length;
  while (effectiveRows > 0 && isRowBlank(rawGrid[effectiveRows - 1])) {
    effectiveRows--;
  }

  if (effectiveRows === 0) {
    result.errorCode = ErrorCodes.EmptyOrInvalidSelection;
    result.errorMessage = '选区内全部为空单元格。';
    return result;
  }

  let dataStartRow = 0;
  if (hasHeader) {
    for (let c = 0; c < totalCols; c++) {
      const h = rawGrid[0][c];
      result.headers.push(isBlankCell(h) ? `列${c + 1}` : String(h).trim());
    }
    dataStartRow = 1;
  } else {
    for (let c = 0; c < totalCols; c++) result.headers.push(`列${c + 1}`);
  }

  let midBlankDropped = 0;
  for (let r = dataStartRow; r < effectiveRows; r++) {
    if (options.hiddenRows && options.hiddenRows[r]) {
      result.hiddenSkippedCount++;
      result.droppedRowIndices.push(r);
      continue;
    }

    const row = rawGrid[r] ?? [];
    if (isRowBlank(row)) {
      midBlankDropped++;
      result.droppedRowIndices.push(r);
      continue;
    }

    const cleanRow: unknown[] = new Array(totalCols);
    let rowDirty = false;
    for (let c = 0; c < totalCols; c++) {
      const cell = row[c];
      if (isExcelError(cell)) {
        result.errorCellCount++;
        rowDirty = true;
        continue;
      }

      if (numericSet.has(c)) {
        const num = tryParseFiniteNumber(cell);
        if (num !== null) {
          cleanRow[c] = num;
        } else {
          if (!isBlankCell(cell)) result.textInNumericCount++;
          rowDirty = true;
        }
      } else {
        cleanRow[c] = isBlankCell(cell) ? '' : String(cell).trim();
      }
    }

    if (rowDirty) {
      result.droppedRowIndices.push(r);
    } else {
      result.cleanRows.push(cleanRow);
    }
  }

  if (midBlankDropped > 0 || result.errorCellCount > 0 || result.textInNumericCount > 0 || result.hiddenSkippedCount > 0) {
    result.warnings.push({
      code: ErrorCodes.BoundaryDegradationWarning,
      message: `数据体检已过滤异常行：中间空行 ${midBlankDropped}、公式错误 ${result.errorCellCount}、非数值文本 ${result.textInNumericCount}、隐藏行 ${result.hiddenSkippedCount}。`
    });
  }

  result.fingerprint = computeGridFingerprint(rawGrid, effectiveRows);

  if (result.cleanRows.length < minCleanRows) {
    result.errorCode = ErrorCodes.InsufficientSampleOrStat;
    result.errorMessage = `清洗后有效数据仅 ${result.cleanRows.length} 行，少于最低要求（${minCleanRows} 行）。`;
    return result;
  }

  result.success = true;
  return result;
}
