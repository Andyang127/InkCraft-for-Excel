import type { GridRect } from '../data/dynamicRangeExpander';

export type AuxResizeAction =
  | 'InPlace'
  | 'GrowInPlace'
  | 'ShrinkAndClearTail'
  | 'RelocateSameSheet'
  | 'MigrateDedicatedSheet'
  | 'FailInsufficientSpace';

export interface AuxResizeDecision {
  action: AuxResizeAction;
  targetRect: GridRect;
  tailClearRect?: GridRect;
  tailColClearRect?: GridRect;
  oldClearRect?: GridRect;
}

export function planAuxResize(
  currentAux: GridRect,
  newTotalRows: number,
  newCols: number,
  isFree: (rect: GridRect) => boolean,
  allowDedicatedSheetFallback = true,
  maxProbeAttempts = 20
): AuxResizeDecision {
  if (newTotalRows <= 0 || newCols <= 0) {
    return { action: 'FailInsufficientSpace', targetRect: currentAux };
  }

  if (newTotalRows === currentAux.rows && newCols === currentAux.cols) {
    return { action: 'InPlace', targetRect: currentAux };
  }

  if (newTotalRows <= currentAux.rows && newCols <= currentAux.cols) {
    const target: GridRect = {
      startRow: currentAux.startRow,
      startCol: currentAux.startCol,
      rows: newTotalRows,
      cols: newCols
    };
    const tailClearRect: GridRect | undefined =
      newTotalRows < currentAux.rows
        ? {
            startRow: currentAux.startRow + newTotalRows,
            startCol: currentAux.startCol,
            rows: currentAux.rows - newTotalRows,
            cols: currentAux.cols
          }
        : undefined;
    const tailColClearRect: GridRect | undefined =
      newCols < currentAux.cols
        ? {
            startRow: currentAux.startRow,
            startCol: currentAux.startCol + newCols,
            rows: newTotalRows,
            cols: currentAux.cols - newCols
          }
        : undefined;
    return { action: 'ShrinkAndClearTail', targetRect: target, tailClearRect, tailColClearRect };
  }

  if (newCols <= currentAux.cols && newTotalRows > currentAux.rows) {
    const extension: GridRect = {
      startRow: currentAux.startRow + currentAux.rows,
      startCol: currentAux.startCol,
      rows: newTotalRows - currentAux.rows + 1,
      cols: currentAux.cols
    };
    if (isFree(extension)) {
      return {
        action: 'GrowInPlace',
        targetRect: {
          startRow: currentAux.startRow,
          startCol: currentAux.startCol,
          rows: newTotalRows,
          cols: newCols
        }
      };
    }
  }

  let probeCol = currentAux.startCol + currentAux.cols + 2;
  for (let attempt = 0; attempt < maxProbeAttempts; attempt++) {
    const candidate: GridRect = {
      startRow: currentAux.startRow,
      startCol: probeCol,
      rows: newTotalRows,
      cols: newCols
    };
    if (isFree(candidate)) {
      return {
        action: 'RelocateSameSheet',
        targetRect: candidate,
        oldClearRect: currentAux
      };
    }
    probeCol += newCols + 2;
  }

  if (allowDedicatedSheetFallback) {
    return {
      action: 'MigrateDedicatedSheet',
      targetRect: { startRow: 1, startCol: 1, rows: newTotalRows, cols: newCols },
      oldClearRect: currentAux
    };
  }

  return { action: 'FailInsufficientSpace', targetRect: currentAux };
}
