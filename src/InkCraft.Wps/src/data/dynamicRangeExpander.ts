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
