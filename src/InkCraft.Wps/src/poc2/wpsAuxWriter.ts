import { ErrorCodes, type SeriesRoleEntry } from '../charts/types';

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
}

export function rgb(r: number, g: number, b: number): number {
  return r | (g << 8) | (b << 16);
}

export function escapeSheetName(sheetName: string): string {
  const needsQuotes = /[^A-Za-z0-9_\u4e00-\u9fff]/.test(sheetName) || /^\d/.test(sheetName);
  if (!needsQuotes) return sheetName;
  return `'${sheetName.replace(/'/g, "''")}'`;
}

export function buildSheetRangeRef(sheetName: string, localRange: string): string {
  return `${escapeSheetName(sheetName)}!${localRange}`;
}

export function appendOrReplaceMetadataEnvelope(existingAlt: string, meta: WpsMetadataPayload): string {
  // Escape <, >, & like Newtonsoft StringEscapeHandling.EscapeHtml so '-->' can never prematurely close the comment
  const json = JSON.stringify(meta)
    .replace(/&/g, '\\u0026')
    .replace(/</g, '\\u003c')
    .replace(/>/g, '\\u003e');
  const block = `<!--InkCraftMeta:v1 ${json}-->`;
  const re = /<!--InkCraftMeta:v1\s+[\s\S]*?-->/;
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
  const r1 = Math.max(1, row - 1);
  const c1 = Math.max(1, col - 1);
  const r2 = row + rows;
  const c2 = col + cols;
  const probe = sheet.Range(sheet.Cells.Item(r1, c1), sheet.Cells.Item(r2, c2));

  try {
    const merged = probe.MergeCells;
    if (merged === true || merged === null) return false;
  } catch {
    // ignore if host does not support MergeCells on multi-area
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
    bannerRange.Font.Size = 9;
    bannerRange.Font.Color = rgb(0x65, 0x6d, 0x76);
  } catch {
    // ignore styling failure on restricted mock/host
  }

  // Single batched 2D Range.Value2 assignment — zero cell-by-cell loops!
  const dataRange = sheet.Range(sheet.Cells.Item(row + 1, col), sheet.Cells.Item(row + dataRows, col + dataCols - 1));
  dataRange.Value2 = matrix;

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
