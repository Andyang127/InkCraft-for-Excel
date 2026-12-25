import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type SeriesRoleEntry } from './types';

export type QuadrantCrosshairMode = 'mean' | 'median' | 'custom';

export interface QuadrantOptions {
  crosshairMode?: QuadrantCrosshairMode;
  customXCross?: number;
  customYCross?: number;
}

export interface QuadrantPointInput {
  label: string;
  x: number;
  y: number;
}

export interface QuadrantPointRow {
  label: string;
  x: number;
  y: number;
  quadrant: number;
}

export interface QuadrantPlan {
  xCross: number;
  yCross: number;
  xMin: number;
  xMax: number;
  yMin: number;
  yMax: number;
  points: QuadrantPointRow[];
}

function median(vals: number[]): number {
  const s = [...vals].sort((a, b) => a - b);
  const n = s.length;
  return n % 2 === 1 ? s[Math.floor(n / 2)] : (s[n / 2 - 1] + s[n / 2]) / 2;
}

export function calculateQuadrant(
  items: QuadrantPointInput[],
  options: QuadrantOptions = {}
): ChartCalculationResult<QuadrantPlan> {
  if (!items || items.length < 2) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '四象限图至少需要 2 个有效散点数据。');
  }

  const xs: number[] = [];
  const ys: number[] = [];
  for (let i = 0; i < items.length; i++) {
    if (!Number.isFinite(items[i].x) || !Number.isFinite(items[i].y)) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `四象限图第 ${i + 1} 项含非法坐标值。`);
    }
    xs.push(items[i].x);
    ys.push(items[i].y);
  }

  const mode = options.crosshairMode ?? 'mean';
  let xCross: number;
  let yCross: number;
  if (mode === 'custom' && options.customXCross !== undefined && options.customYCross !== undefined) {
    if (!Number.isFinite(options.customXCross) || !Number.isFinite(options.customYCross)) {
      return calcFail(
        ErrorCodes.InvalidNumericOrDomainValue,
        '四象限图自定义十字准线坐标包含非法数值（NaN/Infinity）。'
      );
    }
    xCross = options.customXCross;
    yCross = options.customYCross;
  } else if (mode === 'median') {
    xCross = median(xs);
    yCross = median(ys);
  } else {
    xCross = xs.reduce((a, b) => a + b, 0) / xs.length;
    yCross = ys.reduce((a, b) => a + b, 0) / ys.length;
  }

  const xMinRaw = Math.min(...xs);
  const xMaxRaw = Math.max(...xs);
  const yMinRaw = Math.min(...ys);
  const yMaxRaw = Math.max(...ys);
  const xPad = xMaxRaw > xMinRaw ? (xMaxRaw - xMinRaw) * 0.1 : 1;
  const yPad = yMaxRaw > yMinRaw ? (yMaxRaw - yMinRaw) * 0.1 : 1;

  const points: QuadrantPointRow[] = items.map((item, i) => {
    const q = item.x >= xCross ? (item.y >= yCross ? 1 : 4) : item.y >= yCross ? 2 : 3;
    return {
      label: String(item.label ?? '').trim() || `点${i + 1}`,
      x: item.x,
      y: item.y,
      quadrant: q
    };
  });

  const roles: SeriesRoleEntry[] = [
    { index: 1, role: 'primary' },
    { index: 2, role: 'referenceLine' },
    { index: 3, role: 'referenceLine' }
  ];

  return calcOk(
    {
      xCross,
      yCross,
      xMin: Math.min(xMinRaw, xCross) - xPad,
      xMax: Math.max(xMaxRaw, xCross) + xPad,
      yMin: Math.min(yMinRaw, yCross) - yPad,
      yMax: Math.max(yMaxRaw, yCross) + yPad,
      points
    },
    roles
  );
}
