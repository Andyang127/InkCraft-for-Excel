import { isBlankCell } from './dataSanitizer';

export interface GridRect {
  startRow: number;
  startCol: number;
  rows: number;
  cols: number;
}

export type RangeChangeStatus = 'Unchanged' | 'Expanded' | 'Shrunk' | 'EmptyDegenerate';

export interface RangeChangePlan {
  status: RangeChangeStatus;
  previousRect: GridRect;
  newRect: GridRect;
  addedRows: number;
  removedRows: number;
}

export function clampSelectionToUsedRange(selection: GridRect, usedRange: GridRect): GridRect {
  if (selection.rows <= 0 || selection.cols <= 0 || usedRange.rows <= 0 || usedRange.cols <= 0) {
    return selection;
  }

  let startRow = selection.startRow;
  let endRow = selection.startRow + selection.rows - 1;
  let startCol = selection.startCol;
  let endCol = selection.startCol + selection.cols - 1;

  const usedEndRow = usedRange.startRow + usedRange.rows - 1;
  const usedEndCol = usedRange.startCol + usedRange.cols - 1;

  if (endRow > usedEndRow && startRow <= usedEndRow) {
    if (startRow < usedRange.startRow && selection.rows >= 1000) {
      startRow = usedRange.startRow;
    }
    endRow = usedEndRow;
  }

  if (endCol > usedEndCol && startCol <= usedEndCol) {
    if (startCol < usedRange.startCol && selection.cols >= 200) {
      startCol = usedRange.startCol;
    }
    endCol = usedEndCol;
  }

  const clampedRows = Math.max(0, endRow - startRow + 1);
  const clampedCols = Math.max(0, endCol - startCol + 1);
  return clampedRows > 0 && clampedCols > 0
    ? { startRow, startCol, rows: clampedRows, cols: clampedCols }
    : selection;
}

function rowHasData(grid: unknown[][], r: number, startCol: number, cols: number): boolean {
  const row = grid[r];
  if (!row) return false;
  for (let c = 0; c < cols; c++) {
    if (!isBlankCell(row[startCol + c])) return true;
  }
  return false;
}

export function detectRangeChange(
  previous: GridRect,
  probeWindow: unknown[][],
  probeTopRow: number,
  probeLeftCol: number
): RangeChangePlan {
  const winRows = probeWindow.length;
  const winCols = winRows > 0 ? probeWindow[0].length : 0;
  const relStartRow = previous.startRow - probeTopRow;
  const relStartCol = previous.startCol - probeLeftCol;

  if (relStartRow < 0 || relStartCol < 0 || relStartRow >= winRows || relStartCol >= winCols) {
    return {
      status: 'EmptyDegenerate',
      previousRect: previous,
      newRect: { ...previous, rows: 0 },
      addedRows: 0,
      removedRows: previous.rows
    };
  }

  const colSpan = Math.min(previous.cols, winCols - relStartCol);
  const prevEndRel = Math.min(winRows - 1, relStartRow + previous.rows - 1);

  let lastNonBlankInPrev = -1;
  for (let r = relStartRow; r <= prevEndRel; r++) {
    if (rowHasData(probeWindow, r, relStartCol, colSpan)) {
      lastNonBlankInPrev = r;
    }
  }

  if (lastNonBlankInPrev < 0) {
    return {
      status: 'EmptyDegenerate',
      previousRect: previous,
      newRect: { ...previous, rows: 0 },
      addedRows: 0,
      removedRows: previous.rows
    };
  }

  let finalEndRel = lastNonBlankInPrev;
  if (lastNonBlankInPrev === prevEndRel) {
    for (let r = prevEndRel + 1; r < winRows; r++) {
      if (!rowHasData(probeWindow, r, relStartCol, colSpan)) {
        break;
      }
      finalEndRel = r;
    }
  }

  const newRows = finalEndRel - relStartRow + 1;
  const newRect: GridRect = { ...previous, rows: newRows };

  if (newRows > previous.rows) {
    return {
      status: 'Expanded',
      previousRect: previous,
      newRect,
      addedRows: newRows - previous.rows,
      removedRows: 0
    };
  }

  if (newRows < previous.rows) {
    return {
      status: 'Shrunk',
      previousRect: previous,
      newRect,
      addedRows: 0,
      removedRows: previous.rows - newRows
    };
  }

  return {
    status: 'Unchanged',
    previousRect: previous,
    newRect,
    addedRows: 0,
    removedRows: 0
  };
}
