import { ErrorCodes, type SeriesRoleEntry } from '../charts/types';
import { getPrimaryZhFont } from '../styling/wpsChartThemeStyler';

export interface WpsWorkbookLike {
  Worksheets: {
    Count: number;
    Item: (indexOrName: number | string) => any;
    Add: (before?: any, after?: any) => any;
  };
  Names: {
    Add: (name: string, refersTo: unknown) => any;
  };
}

export interface WpsAuxPlacement {
  sheet: any;
  sheetName: string;
  startRow: number;
  startCol: number;
  rows: number;
  cols: number;
  address: string;
}

export interface WpsMetadataPayload {
  schemaVersion: 1;
  id: string;
  objectModel: 'Chart' | 'ChartGroup' | 'RangeVisual';
  chartType: string;
  groupId?: string;
  sourceSheet: { name: string };
  sourceRange: string;
  auxMode: 'dedicatedSheet' | 'sameSheetRight';
  auxSheet: { name: string };
  auxRange: string;
  refreshMode: 'liveFormula' | 'staticSnapshot';
  seriesRoles: SeriesRoleEntry[];
  degradedFlags: string[];
  memberIds?: string[];
  params?: Record<string, unknown>;
  sourceFingerprint?: string;
  sourceRows?: number;
  sourceCols?: number;
  themeId?: string;
  canvasPreset?: string;
}

export function rgb(r: number, g: number, b: number): number {
  return r | (g << 8) | (b << 16);
}

export function escapeSheetName(sheetName: string): string {
  if (!sheetName || !sheetName.trim()) {
    throw new Error('Sheet name cannot be empty.');
  }
  return `'${sheetName.replace(/'/g, "''")}'`;
}

export function buildSheetRangeRef(sheetName: string, localRange: string): string {
  if (!localRange || !localRange.trim()) {
    throw new Error('Range reference cannot be empty.');
  }
  return `${escapeSheetName(sheetName)}!${localRange.trim()}`;
}

export function appendOrReplaceMetadataEnvelope(existingAlt: string, meta: WpsMetadataPayload): string {
  const normalized: WpsMetadataPayload = {
    ...meta,
    memberIds: meta.memberIds ?? [],
    params: meta.params ?? {}
  };
  // Escape <, >, & identically to Newtonsoft StringEscapeHandling.EscapeHtml so '-->' can never close the comment
  const json = JSON.stringify(normalized)
    .replace(/&/g, '\\u0026')
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e');
  const block = `<!--INKCRAFT:${json}-->`;
  const re = /<!--INKCRAFT:[\s\S]*?-->/;
  if (re.test(existingAlt)) {
    return existingAlt.replace(re, block);
  }
  return existingAlt ? `${existingAlt}\n${block}` : block;
}

export function getOrCreateWpsSheet(wb: WpsWorkbookLike, sheetName: string): any {
  const count = wb.Worksheets.Count;
  for (let i = 1; i <= count; i++) {
    const ws = wb.Worksheets.Item(i);
    if (ws && String(ws.Name).toLowerCase() === sheetName.toLowerCase()) {
      return ws;
    }
  }
  const last = count > 0 ? wb.Worksheets.Item(count) : undefined;
  const created = wb.Worksheets.Add(undefined, last);
  created.Name = sheetName;
  return created;
}

export function recreateWpsDemoSheet(wb: WpsWorkbookLike, sheetName: string): any {
  const count = wb.Worksheets.Count;
  for (let i = 1; i <= count; i++) {
    const ws = wb.Worksheets.Item(i);
    if (ws && String(ws.Name).toLowerCase() === sheetName.toLowerCase()) {
      ws.Cells.Clear();
      while (ws.ChartObjects().Count > 0) {
        ws.ChartObjects(1).Delete();
      }
      return ws;
    }
  }
  const last = count > 0 ? wb.Worksheets.Item(count) : undefined;
  const created = wb.Worksheets.Add(undefined, last);
  created.Name = sheetName;
  return created;
}

function isBlockFree(sheet: any, row: number, col: number, rows: number, cols: number): boolean {
  const MAX_ROWS = 1048576;
  const MAX_COLS = 16384;
  const r1 = Math.max(1, row - 1);
  const c1 = Math.max(1, col - 1);
  const r2 = row + rows;
  const c2 = col + cols;
  if (r2 > MAX_ROWS || c2 > MAX_COLS) return false;

  const probe = sheet.Range(sheet.Cells.Item(r1, c1), sheet.Cells.Item(r2, c2));

  try {
    const merged = probe.MergeCells;
    if (merged === true || merged === null) return false;
  } catch {
    return false;
  }

  try {
    const hasFormula = probe.HasFormula;
    if (hasFormula === true || hasFormula === null) return false;
  } catch {
    return false;
  }

  try {
    const listObjects = sheet.ListObjects;
    if (listObjects && typeof listObjects.Count === 'number') {
      for (let i = 1; i <= listObjects.Count; i++) {
        const loRange = listObjects.Item(i)?.Range;
        if (!loRange) continue;
        const loR1 = Number(loRange.Row);
        const loC1 = Number(loRange.Column);
        const loR2 = loR1 + Number(loRange.Rows?.Count ?? 1) - 1;
        const loC2 = loC1 + Number(loRange.Columns?.Count ?? 1) - 1;
        if (r1 <= loR2 && r2 >= loR1 && c1 <= loC2 && c2 >= loC1) {
          return false;
        }
      }
    }
  } catch {
    // ignore only if worksheet does not expose ListObjects
  }

  const raw = probe.Value2;
  if (Array.isArray(raw)) {
    for (const rowArr of raw) {
      if (Array.isArray(rowArr)) {
        for (const cell of rowArr) {
          if (cell !== null && cell !== undefined && String(cell) !== '') return false;
        }
      } else if (rowArr !== null && rowArr !== undefined && String(rowArr) !== '') {
        return false;
      }
    }
    return true;
  }

  return raw === null || raw === undefined || String(raw) === '';
}

export function allocateAndWriteWpsAux(
  sheet: any,
  preferredRow: number,
  preferredCol: number,
  matrix: unknown[][],
  chartType: string,
  refreshMode: string,
  id: string,
  shiftDown = false
): WpsAuxPlacement {
  const dataRows = matrix.length;
  const dataCols = dataRows > 0 ? matrix[0].length : 1;
  const totalRows = dataRows + 1; // +1 banner row

  let row = Math.max(1, preferredRow);
  let col = Math.max(1, preferredCol);
  let placed = false;

  for (let attempt = 0; attempt < 20; attempt++) {
    if (isBlockFree(sheet, row, col, totalRows, dataCols)) {
      placed = true;
      break;
    }
    if (shiftDown) row += totalRows + 2;
    else col += dataCols + 2;
  }

  if (!placed) {
    throw new Error(`[${ErrorCodes.AuxWriteFailed}] 辅助区防覆盖探测超过上限（20 次），请清理空白区域或切换独立辅助表。`);
  }

  const bannerRange = sheet.Range(sheet.Cells.Item(row, col), sheet.Cells.Item(row, col + dataCols - 1));
  sheet.Cells.Item(row, col).Value2 = `[墨语辅助区 | ID: ${id} | ${chartType} | ${refreshMode} | 请勿手动修改结构]`;
  try {
    bannerRange.Interior.Color = rgb(0xf2, 0xf2, 0xf2);
    bannerRange.Font.Name = getPrimaryZhFont();
    bannerRange.Font.Size = 8.5;
    bannerRange.Font.Color = rgb(0x65, 0x6d, 0x76);
  } catch {
    // ignore styling failure on restricted mock/host
  }

  // Single batched 2D Range.Value2 assignment — zero cell-by-cell loops!
  const dataRange = sheet.Range(sheet.Cells.Item(row + 1, col), sheet.Cells.Item(row + dataRows, col + dataCols - 1));
  dataRange.Value2 = matrix;
  try {
    dataRange.Font.Name = getPrimaryZhFont();
    dataRange.Font.Size = 9.5;
    if (dataRows >= 2 && chartType !== 'waffle') {
      const headerRange = sheet.Range(sheet.Cells.Item(row + 1, col), sheet.Cells.Item(row + 1, col + dataCols - 1));
      headerRange.Interior.Color = rgb(0xf6, 0xf8, 0xfa);
      headerRange.Font.Bold = true;
      headerRange.Font.Color = rgb(0x1f, 0x23, 0x28);
    }
  } catch {
    // ignore styling failure on restricted mock/host
  }

  const fullRange = sheet.Range(sheet.Cells.Item(row, col), sheet.Cells.Item(row + dataRows, col + dataCols - 1));
  return {
    sheet,
    sheetName: String(sheet.Name ?? ''),
    startRow: row + 1,
    startCol: col,
    rows: dataRows,
    cols: dataCols,
    address: String(fullRange.Address ?? '')
  };
}

export function extractWpsMetadata(altText: string): WpsMetadataPayload | null {
  if (!altText) return null;
  const m = /<!--INKCRAFT:([\s\S]*?)-->/.exec(altText);
  if (!m) return null;
  try {
    return JSON.parse(m[1]) as WpsMetadataPayload;
  } catch {
    return null;
  }
}

export function attachWpsChartMetadata(
  chartObject: any,
  meta: WpsMetadataPayload
): void {
  let existingAlt = '';
  try {
    existingAlt = String(chartObject.ShapeRange?.AlternativeText ?? '');
  } catch {
    existingAlt = '';
  }
  if (chartObject.ShapeRange) {
    chartObject.ShapeRange.AlternativeText = appendOrReplaceMetadataEnvelope(existingAlt, meta);
  }
}
