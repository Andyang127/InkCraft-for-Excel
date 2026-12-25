import { calcFail, calcOk, ErrorCodes, type ChartCalculationResult } from './types';

export interface PanelSeriesInput {
  name: string;
  values: number[];
}

export interface PanelSubplotRect {
  index: number;
  name: string;
  gridRow: number;
  gridCol: number;
  leftPt: number;
  topPt: number;
  widthPt: number;
  heightPt: number;
}

export interface PanelLayoutPlan {
  groupId: string;
  gridCols: number;
  gridRows: number;
  xMin: number;
  xMax: number;
  yMin: number;
  yMax: number;
  subplots: PanelSubplotRect[];
}

export function calculatePanelLayout(
  xValues: number[],
  series: PanelSeriesInput[],
  overrideCols?: number,
  subplotWidthPt = 240,
  subplotHeightPt = 160,
  gapPt = 12
): ChartCalculationResult<PanelLayoutPlan> {
  if (!xValues || xValues.length < 2 || !series || series.length < 2 || series.length > 20) {
    return calcFail(ErrorCodes.InsufficientSampleOrStat, '面板图需要至少 2 个 X 节点以及 2 至 20 列同量纲 Y 序列。');
  }

  for (const x of xValues) {
    if (!Number.isFinite(x)) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, '面板图 X 列含非法数值。');
    }
  }

  let yMin = Number.POSITIVE_INFINITY;
  let yMax = Number.NEGATIVE_INFINITY;

  for (const s of series) {
    if (!s.values || s.values.length !== xValues.length) {
      return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `序列「${s.name}」长度与 X 轴不一致。`);
    }
    for (const v of s.values) {
      if (!Number.isFinite(v)) {
        return calcFail(ErrorCodes.InvalidNumericOrDomainValue, `序列「${s.name}」含非法数值。`);
      }
      if (v < yMin) yMin = v;
      if (v > yMax) yMax = v;
    }
  }

  const defaultCols = Math.min(3, Math.ceil(Math.sqrt(series.length)));
  const gridCols = overrideCols && overrideCols >= 1 ? Math.min(series.length, overrideCols) : defaultCols;
  const gridRows = Math.ceil(series.length / gridCols);

  const subplots: PanelSubplotRect[] = series.map((s, i) => {
    const gridRow = Math.floor(i / gridCols);
    const gridCol = i % gridCols;
    return {
      index: i,
      name: s.name,
      gridRow,
      gridCol,
      leftPt: gridCol * (subplotWidthPt + gapPt),
      topPt: gridRow * (subplotHeightPt + gapPt),
      widthPt: subplotWidthPt,
      heightPt: subplotHeightPt
    };
  });

  return calcOk(
    {
      groupId: `IC_GRP_${Date.now()}`,
      gridCols,
      gridRows,
      xMin: Math.min(...xValues),
      xMax: Math.max(...xValues),
      yMin,
      yMax,
      subplots
    },
    [{ index: 1, role: 'primary' }]
  );
}
