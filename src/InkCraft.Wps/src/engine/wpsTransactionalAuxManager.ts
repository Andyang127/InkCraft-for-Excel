import { ErrorCodes } from '../charts/types';
import type { GridRect } from '../data/dynamicRangeExpander';
import { planAuxResize, type AuxResizeDecision } from '../layout/auxResizePlanner';
import {
  allocateAndWriteWpsAux,
  getOrCreateWpsSheet,
  rgb,
  type WpsAuxPlacement,
  type WpsWorkbookLike
} from '../poc2/wpsAuxWriter';
import { getPrimaryZhFont } from '../styling/wpsChartThemeStyler';

export interface TransactionalAuxCommit {
  placement: WpsAuxPlacement;
  decision: AuxResizeDecision;
  finalizeAfterRebind: () => void;
  rollbackOnRebindError: () => void;
}

export function parseA1Rect(address: string): GridRect | null {
  if (!address) return null;
  const clean = address.replace(/^.*!/, '').trim();
  const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(clean);
  if (!m) return null;
  const c1 = colLetterToIndex(m[1]);
  const r1 = Number(m[2]);
  const c2 = m[3] ? colLetterToIndex(m[3]) : c1;
  const r2 = m[4] ? Number(m[4]) : r1;
  return {
    startRow: Math.min(r1, r2),
    startCol: Math.min(c1, c2),
    rows: Math.abs(r2 - r1) + 1,
    cols: Math.abs(c2 - c1) + 1
  };
}

export function colLetterToIndex(letters: string): number {
  let n = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    n = n * 26 + (upper.charCodeAt(i) - 64);
  }
  return n;
}

export function colIndexToLetter(col: number): string {
  let s = '';
  let n = col;
  while (n > 0) {
    n--;
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26);
  }
  return s;
}

export function formatA1Rect(rect: GridRect): string {
  const c1 = colIndexToLetter(rect.startCol);
  const c2 = colIndexToLetter(rect.startCol + rect.cols - 1);
  return `$${c1}$${rect.startRow}:$${c2}$${rect.startRow + rect.rows - 1}`;
}

function isWpsRectFree(sheet: any, rect: GridRect): boolean {
  const r2 = rect.startRow + rect.rows - 1;
  const c2 = rect.startCol + rect.cols - 1;
  if (r2 > 1048576 || c2 > 16384) return false;
  const probe = sheet.Range(sheet.Cells.Item(rect.startRow, rect.startCol), sheet.Cells.Item(r2, c2));
  try {
    if (probe.MergeCells === true || probe.MergeCells === null) return false;
  } catch {
    return false;
  }
  try {
    if (probe.HasFormula === true || probe.HasFormula === null) return false;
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
        if (rect.startRow <= loR2 && r2 >= loR1 && rect.startCol <= loC2 && c2 >= loC1) {
          return false;
        }
      }
    }
  } catch {
    // ignore if ListObjects not exposed
  }
  const raw = probe.Value2;
  if (Array.isArray(raw)) {
    for (const row of raw) {
      if (Array.isArray(row)) {
        for (const cell of row) {
          if (cell !== null && cell !== undefined && String(cell) !== '') return false;
        }
      } else if (row !== null && row !== undefined && String(row) !== '') {
        return false;
      }
    }
    return true;
  }
  return raw === null || raw === undefined || String(raw) === '';
}

function clearRect(sheet: any, rect: GridRect): void {
  const rng = sheet.Range(
    sheet.Cells.Item(rect.startRow, rect.startCol),
    sheet.Cells.Item(rect.startRow + rect.rows - 1, rect.startCol + rect.cols - 1)
  );
  if (typeof rng.Clear === 'function') rng.Clear();
  else if (typeof rng.ClearContents === 'function') rng.ClearContents();
}

function writeAuxBlockAt(
  sheet: any,
  target: GridRect,
  matrix: unknown[][],
  chartType: string,
  refreshMode: string,
  id: string
): WpsAuxPlacement {
  const dataRows = matrix.length;
  const dataCols = dataRows > 0 ? matrix[0].length : 1;
  const bannerRange = sheet.Range(
    sheet.Cells.Item(target.startRow, target.startCol),
    sheet.Cells.Item(target.startRow, target.startCol + dataCols - 1)
  );
  sheet.Cells.Item(target.startRow, target.startCol).Value2 =
    `[墨语辅助区 | ID: ${id} | ${chartType} | ${refreshMode} | 请勿手动修改结构]`;
  try {
    bannerRange.Interior.Color = rgb(0xf2, 0xf2, 0xf2);
    bannerRange.Font.Name = getPrimaryZhFont();
    bannerRange.Font.Size = 8.5;
    bannerRange.Font.Color = rgb(0x65, 0x6d, 0x76);
  } catch { /* ignore */ }

  const dataRange = sheet.Range(
    sheet.Cells.Item(target.startRow + 1, target.startCol),
    sheet.Cells.Item(target.startRow + dataRows, target.startCol + dataCols - 1)
  );
  dataRange.Value2 = matrix;

  const fullRange = sheet.Range(
    sheet.Cells.Item(target.startRow, target.startCol),
    sheet.Cells.Item(target.startRow + dataRows, target.startCol + dataCols - 1)
  );

  return {
    sheet,
    sheetName: String(sheet.Name ?? ''),
    startRow: target.startRow + 1,
    startCol: target.startCol,
    rows: dataRows,
    cols: dataCols,
    address: String(fullRange.Address ?? formatA1Rect(target))
  };
}

/**
 * Transactionally resizes, shrinks (tail cleared ONLY AFTER caller rebinds series),
 * or relocates/migrates an auxiliary block without ever overwriting user formulas or data.
 */
export function prepareTransactionalAuxUpdate(
  wb: WpsWorkbookLike,
  currentSheet: any,
  currentFullAuxRect: GridRect,
  matrix: unknown[][],
  chartType: string,
  refreshMode: string,
  id: string
): TransactionalAuxCommit {
  const newTotalRows = matrix.length + 1;
  const newCols = matrix.length > 0 ? matrix[0].length : 1;

  const decision = planAuxResize(
    currentFullAuxRect,
    newTotalRows,
    newCols,
    (rect) => isWpsRectFree(currentSheet, rect),
    true
  );

  if (decision.action === 'FailInsufficientSpace') {
    throw new Error(`[${ErrorCodes.AuxWriteFailed}] 辅助区扩展空间不足，且无法迁移。`);
  }

  if (decision.action === 'MigrateDedicatedSheet') {
    const dataSheet = getOrCreateWpsSheet(wb, '_InkCraft_Data');
    const placement = allocateAndWriteWpsAux(dataSheet, 1, 1, matrix, chartType, refreshMode, id, true);
    const writtenRect = parseA1Rect(placement.address);
    return {
      placement,
      decision,
      finalizeAfterRebind: () => {
        if (decision.oldClearRect) clearRect(currentSheet, decision.oldClearRect);
      },
      rollbackOnRebindError: () => {
        if (writtenRect) clearRect(dataSheet, writtenRect);
      }
    };
  }

  let originalSnapshot: unknown = null;
  if (
    decision.action === 'InPlace' ||
    decision.action === 'GrowInPlace' ||
    decision.action === 'ShrinkAndClearTail'
  ) {
    try {
      originalSnapshot = currentSheet.Range(
        currentSheet.Cells.Item(currentFullAuxRect.startRow, currentFullAuxRect.startCol),
        currentSheet.Cells.Item(
          currentFullAuxRect.startRow + currentFullAuxRect.rows - 1,
          currentFullAuxRect.startCol + currentFullAuxRect.cols - 1
        )
      ).Value2;
    } catch {
      originalSnapshot = null;
    }
  }

  const placement = writeAuxBlockAt(currentSheet, decision.targetRect, matrix, chartType, refreshMode, id);
  return {
    placement,
    decision,
    finalizeAfterRebind: () => {
      if (decision.tailClearRect) clearRect(currentSheet, decision.tailClearRect);
      if (decision.tailColClearRect) clearRect(currentSheet, decision.tailColClearRect);
      if (decision.oldClearRect) clearRect(currentSheet, decision.oldClearRect);
    },
    rollbackOnRebindError: () => {
      if (decision.action === 'RelocateSameSheet') {
        clearRect(currentSheet, decision.targetRect);
      } else if (originalSnapshot !== null) {
        try {
          if (decision.action === 'GrowInPlace') clearRect(currentSheet, decision.targetRect);
          currentSheet.Range(
            currentSheet.Cells.Item(currentFullAuxRect.startRow, currentFullAuxRect.startCol),
            currentSheet.Cells.Item(
              currentFullAuxRect.startRow + currentFullAuxRect.rows - 1,
              currentFullAuxRect.startCol + currentFullAuxRect.cols - 1
            )
          ).Value2 = originalSnapshot;
        } catch {
          // ignore
        }
      }
    }
  };
}
