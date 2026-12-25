using System;

namespace InkCraft.Core.Data;

public readonly struct GridRect
{
    public int StartRow { get; }
    public int StartCol { get; }
    public int Rows { get; }
    public int Cols { get; }
    public int EndRow => StartRow + Math.Max(0, Rows) - 1;
    public int EndCol => StartCol + Math.Max(0, Cols) - 1;

    public GridRect(int startRow, int startCol, int rows, int cols)
    {
        StartRow = startRow;
        StartCol = startCol;
        Rows = Math.Max(0, rows);
        Cols = Math.Max(0, cols);
    }
}

public enum RangeChangeStatus
{
    Unchanged,
    Expanded,
    Shrunk,
    EmptyDegenerate
}

public sealed class RangeChangePlan
{
    public RangeChangeStatus Status { get; set; }
    public GridRect PreviousRect { get; set; }
    public GridRect NewRect { get; set; }
    public int AddedRows { get; set; }
    public int RemovedRows { get; set; }
}

public static class DynamicRangeExpander
{
    /// <summary>
    /// Probes contiguous non-empty rows starting at <paramref name="previous"/> within <paramref name="probeWindow"/>.
    /// Stops expanding at the first full blank row so disconnected footer notes are never absorbed.
    /// </summary>
    public static RangeChangePlan Detect(GridRect previous, object?[,] probeWindow, int probeTopRow, int probeLeftCol)
    {
        var rLo = probeWindow.GetLowerBound(0);
        var cLo = probeWindow.GetLowerBound(1);
        var winRows = probeWindow.GetLength(0);
        var winCols = probeWindow.GetLength(1);

        var relStartRow = previous.StartRow - probeTopRow;
        var relStartCol = previous.StartCol - probeLeftCol;

        if (relStartRow < 0 || relStartCol < 0 || relStartRow >= winRows || relStartCol >= winCols)
        {
            return new RangeChangePlan
            {
                Status = RangeChangeStatus.EmptyDegenerate,
                PreviousRect = previous,
                NewRect = new GridRect(previous.StartRow, previous.StartCol, 0, previous.Cols),
                RemovedRows = previous.Rows
            };
        }

        var colSpan = Math.Min(previous.Cols, winCols - relStartCol);
        var prevEndRel = Math.Min(winRows - 1, relStartRow + previous.Rows - 1);

        // 1. Find last non-blank row inside previous rect (detect shrinkage)
        var lastNonBlankInPrev = -1;
        for (var r = relStartRow; r <= prevEndRel; r++)
        {
            if (RowHasData(probeWindow, rLo + r, cLo + relStartCol, colSpan))
            {
                lastNonBlankInPrev = r;
            }
        }

        if (lastNonBlankInPrev < 0)
        {
            return new RangeChangePlan
            {
                Status = RangeChangeStatus.EmptyDegenerate,
                PreviousRect = previous,
                NewRect = new GridRect(previous.StartRow, previous.StartCol, 0, previous.Cols),
                RemovedRows = previous.Rows
            };
        }

        var finalEndRel = lastNonBlankInPrev;

        // 2. If the last row of previous rect still has data, scan downward contiguously until the first full blank row
        if (lastNonBlankInPrev == prevEndRel)
        {
            for (var r = prevEndRel + 1; r < winRows; r++)
            {
                if (!RowHasData(probeWindow, rLo + r, cLo + relStartCol, colSpan))
                {
                    break; // Stop at first blank row -> isolates footer notes
                }
                finalEndRel = r;
            }
        }

        var newRows = finalEndRel - relStartRow + 1;
        var newRect = new GridRect(previous.StartRow, previous.StartCol, newRows, previous.Cols);

        if (newRows > previous.Rows)
        {
            return new RangeChangePlan
            {
                Status = RangeChangeStatus.Expanded,
                PreviousRect = previous,
                NewRect = newRect,
                AddedRows = newRows - previous.Rows,
                RemovedRows = 0
            };
        }

        if (newRows < previous.Rows)
        {
            return new RangeChangePlan
            {
                Status = RangeChangeStatus.Shrunk,
                PreviousRect = previous,
                NewRect = newRect,
                AddedRows = 0,
                RemovedRows = previous.Rows - newRows
            };
        }

        return new RangeChangePlan
        {
            Status = RangeChangeStatus.Unchanged,
            PreviousRect = previous,
            NewRect = newRect,
            AddedRows = 0,
            RemovedRows = 0
        };
    }

    private static bool RowHasData(object?[,] grid, int r, int startCol, int cols)
    {
        for (var c = 0; c < cols; c++)
        {
            if (!DataSanitizer.IsBlank(grid[r, startCol + c])) return true;
        }
        return false;
    }
}
