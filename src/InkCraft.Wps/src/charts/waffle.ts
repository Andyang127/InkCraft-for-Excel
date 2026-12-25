import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult } from './types';

export interface WafflePlan {
  percentage: number;
  highlightCount: number;
  grid: number[][];
}

export function calculateWaffle(pct: number): ChartCalculationResult<WafflePlan> {
  if (!Number.isFinite(pct) || pct < 0 || pct > 1) {
    return calcFail(ErrorCodes.InvalidNumericOrDomainValue, '华夫饼图输入必须位于 [0, 1] 区间内。');
  }

  const highlightCount = Math.max(0, Math.min(100, Math.floor(pct * 100 + 0.5)));
  const grid: number[][] = Array.from({ length: 10 }, () => new Array<number>(10).fill(0));
  let val = 1;
  for (let r = 9; r >= 0; r--) {
    for (let c = 0; c < 10; c++) {
      grid[r][c] = val++;
    }
  }

  return calcOk({ percentage: pct, highlightCount, grid });
}
