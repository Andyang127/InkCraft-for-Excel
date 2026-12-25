using System;
using InkCraft.Core.Data;

namespace InkCraft.Core.Layout;

public enum AuxResizeAction
{
    InPlace,
    GrowInPlace,
    ShrinkAndClearTail,
    RelocateSameSheet,
    MigrateDedicatedSheet,
    FailInsufficientSpace
}

public sealed class AuxResizeDecision
{
    public AuxResizeAction Action { get; set; }
    public GridRect TargetRect { get; set; }
    public GridRect? TailClearRect { get; set; }
    public GridRect? TailColClearRect { get; set; }
    public GridRect? OldClearRect { get; set; }
}

public static class AuxResizePlanner
{
    public static AuxResizeDecision Plan(
        GridRect currentAux,
        int newTotalRows,
        int newCols,
        Func<GridRect, bool> isFree,
        bool allowDedicatedSheetFallback = true,
        int maxProbeAttempts = 20)
    {
        if (newTotalRows <= 0 || newCols <= 0)
        {
            return new AuxResizeDecision
            {
                Action = AuxResizeAction.FailInsufficientSpace,
                TargetRect = currentAux
            };
        }

        // Exact same footprint
        if (newTotalRows == currentAux.Rows && newCols == currentAux.Cols)
        {
            return new AuxResizeDecision
            {
                Action = AuxResizeAction.InPlace,
                TargetRect = currentAux
            };
        }

        // Shrink rows and/or cols: keep top-left, shrink series FIRST, then clear trailing rows/cols
        if (newTotalRows <= currentAux.Rows && newCols <= currentAux.Cols)
        {
            var target = new GridRect(currentAux.StartRow, currentAux.StartCol, newTotalRows, newCols);
            GridRect? tail = null;
            if (newTotalRows < currentAux.Rows)
            {
                tail = new GridRect(
                    currentAux.StartRow + newTotalRows,
                    currentAux.StartCol,
                    currentAux.Rows - newTotalRows,
                    currentAux.Cols);
            }
            GridRect? tailCols = null;
            if (newCols < currentAux.Cols)
            {
                tailCols = new GridRect(
                    currentAux.StartRow,
                    currentAux.StartCol + newCols,
                    newTotalRows,
                    currentAux.Cols - newCols);
            }
            return new AuxResizeDecision
            {
                Action = AuxResizeAction.ShrinkAndClearTail,
                TargetRect = target,
                TailClearRect = tail,
                TailColClearRect = tailCols
            };
        }

        // Grow in place if columns did not expand and the newly required rows below (plus 1-row safety margin) are free
        if (newCols <= currentAux.Cols && newTotalRows > currentAux.Rows)
        {
            var extension = new GridRect(
                currentAux.StartRow + currentAux.Rows,
                currentAux.StartCol,
                (newTotalRows - currentAux.Rows) + 1,
                currentAux.Cols);
            if (isFree(extension))
            {
                return new AuxResizeDecision
                {
                    Action = AuxResizeAction.GrowInPlace,
                    TargetRect = new GridRect(currentAux.StartRow, currentAux.StartCol, newTotalRows, newCols)
                };
            }
        }

        // Otherwise relocate safely on same sheet (shifting right in chunks of newCols + 2)
        var probeCol = currentAux.StartCol + currentAux.Cols + 2;
        for (var attempt = 0; attempt < maxProbeAttempts; attempt++)
        {
            var candidate = new GridRect(currentAux.StartRow, probeCol, newTotalRows, newCols);
            if (isFree(candidate))
            {
                return new AuxResizeDecision
                {
                    Action = AuxResizeAction.RelocateSameSheet,
                    TargetRect = candidate,
                    OldClearRect = currentAux
                };
            }
            probeCol += newCols + 2;
        }

        if (allowDedicatedSheetFallback)
        {
            return new AuxResizeDecision
            {
                Action = AuxResizeAction.MigrateDedicatedSheet,
                TargetRect = new GridRect(1, 1, newTotalRows, newCols),
                OldClearRect = currentAux
            };
        }

        return new AuxResizeDecision
        {
            Action = AuxResizeAction.FailInsufficientSpace,
            TargetRect = currentAux
        };
    }
}
