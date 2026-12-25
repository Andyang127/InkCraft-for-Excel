using System;
using InkCraft.Core.Host;

namespace InkCraft.Core.Charts;

public sealed class WafflePlan
{
    public double Percentage { get; set; }
    public int HighlightCount { get; set; }
    /// <summary>10x10 grid where row 9, col 0 (bottom-left) = 1 and row 0, col 9 (top-right) = 100.</summary>
    public int[,] Grid { get; } = new int[10, 10];
}

public static class WaffleCalculator
{
    public static ChartCalculationResult<WafflePlan> Calculate(double pct)
    {
        if (double.IsNaN(pct) || double.IsInfinity(pct) || pct < 0.0 || pct > 1.0)
        {
            return ChartCalculationResult<WafflePlan>.Fail(
                ErrorCodes.InvalidNumericOrDomainValue,
                "华夫饼图输入必须位于 [0, 1] 区间内（如 0.125 表示 12.5%）。");
        }

        var highlightCount = (int)Math.Floor(pct * 100.0 + 0.5);
        var plan = new WafflePlan
        {
            Percentage = pct,
            HighlightCount = Math.Max(0, Math.Min(100, highlightCount))
        };

        var val = 1;
        for (var r = 9; r >= 0; r--)
        {
            for (var c = 0; c < 10; c++)
            {
                plan.Grid[r, c] = val++;
            }
        }

        return ChartCalculationResult<WafflePlan>.Ok(plan);
    }
}
