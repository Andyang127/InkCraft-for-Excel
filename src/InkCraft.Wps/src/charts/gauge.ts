import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult, type ChartWarning } from './types';

export interface GaugeInput {
  current: number;
  min: number;
  max: number;
  thresholds?: number[];
  pointerWidth?: number;
}

export interface GaugePlan {
  displayValue: number;
  clampedPct: number;
  firstSliceAngle: number;
  donutSlices: number[];
  pointerSlices: number[];
  bandCount: number;
}

export function calculateGauge(input: GaugeInput): ChartCalculationResult<GaugePlan> {
  const w = input.pointerWidth ?? 2;
  if (!Number.isFinite(input.current) || !Number.isFinite(input.min) || !Number.isFinite(input.max) || !Number.isFinite(w) || w <= 0 || w >= 50) {
    return calcFail(ErrorCodes.InvalidNumericOrDomainValue, '仪表盘参数含非法值。');
  }
  if (input.max <= input.min) {
    return calcFail(ErrorCodes.InvalidNumericOrDomainValue, '仪表盘最大值必须严格大于最小值（max > min）。');
  }

  const thresholds = input.thresholds ?? [];
  if (thresholds.length !== 0 && thresholds.length !== 2 && thresholds.length !== 4) {
    return calcFail(ErrorCodes.InvalidNumericOrDomainValue, '仪表盘分段切点须为 0、2 或 4 个。');
  }

  let prev = input.min;
  for (const t of thresholds) {
    if (!Number.isFinite(t) || t <= prev || t >= input.max) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, '仪表盘分段阈值必须严格递增且位于 (min, max) 内。');
    }
    prev = t;
  }

  const span = input.max - input.min;
  const rawPct = (input.current - input.min) / span;
  const warnings: ChartWarning[] = [];
  let clampedPct = rawPct;
  if (rawPct < 0 || rawPct > 1) {
    clampedPct = Math.max(0, Math.min(1, rawPct));
    warnings.push({
      code: ErrorCodes.BoundaryDegradationWarning,
      message: `当前值 ${input.current} 超出 [${input.min}, ${input.max}]，指针已钳位至边界。`
    });
  }

  const pos = Math.max(0, Math.min(100 - w, clampedPct * 100 - w / 2));
  const donutSlices: number[] = [];
  if (thresholds.length === 0) {
    donutSlices.push(100);
  } else {
    let prevEdge = input.min;
    for (const t of thresholds) {
      donutSlices.push(((t - prevEdge) / span) * 100);
      prevEdge = t;
    }
    donutSlices.push(((input.max - prevEdge) / span) * 100);
  }
  donutSlices.push(100);

  return calcOk(
    {
      displayValue: input.current,
      clampedPct,
      firstSliceAngle: 270,
      donutSlices,
      pointerSlices: [pos, w, 200 - pos - w],
      bandCount: thresholds.length === 0 ? 1 : thresholds.length + 1
    },
    [
      { index: 1, role: 'thresholdBand' },
      { index: 2, role: 'primary' }
    ],
    warnings
  );
}
