import { calculateBoxplot } from '../charts/boxplot';
import { calculateHistogram } from '../charts/histogram';
import {
  ALERT_COLOR,
  DEFAULT_HEIGHT_PT,
  DEFAULT_WIDTH_PT,
  INK_BLUE_ORANGE_SERIES,
  TITLE_COLOR,
  applyWpsChartBaseStyle,
  styleWpsAxis,
  styleWpsDataLabels
} from '../styling/wpsChartThemeStyler';
import {
  allocateAndWriteWpsAux,
  attachWpsChartMetadata,
  buildSheetRangeRef,
  recreateWpsDemoSheet,
  rgb,
  type WpsWorkbookLike
} from './wpsAuxWriter';

const XL_COLUMN_CLUSTERED = 51;
const XL_COLUMN_STACKED = 52;
const XL_XY_SCATTER = -4169;
const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_PRIMARY = 1;
const XL_ERROR_BAR_DIR_Y = 1;
const XL_ERROR_BAR_INCLUDE_PLUS = 2;
const XL_ERROR_BAR_INCLUDE_MINUS = 3;
const XL_ERROR_BAR_TYPE_CUSTOM = -4114;
const XL_COLUMNS = 2;
const XL_LABEL_POSITION_OUTSIDE_END = 2;
const XL_MARKER_STYLE_DIAMOND = 2;
const XL_MARKER_STYLE_CIRCLE = 8;

export function buildWpsPoc2DemoSheet(wb: WpsWorkbookLike): string {
  const ws = recreateWpsDemoSheet(wb, 'PoC2_统计图验证');
  const sheetName = String(ws.Name || 'PoC2_统计图验证');

  // 1. Histogram (batched 2D Value2 + single batched 2D Formula write for COUNTIFS)
  const histData = [10, 12, 13, 14, 15, 15, 16, 17, 18, 20];
  const srcMatrix: unknown[][] = [['样本实测值'], ...histData.map((v) => [v])];
  ws.Range(ws.Cells.Item(1, 1), ws.Cells.Item(histData.length + 1, 1)).Value2 = srcMatrix;

  const srcRef = buildSheetRangeRef(sheetName, '$A$2:$A$11');
  const histRes = calculateHistogram(histData, { sourceRangeRef: srcRef });
  if (!histRes.success || !histRes.value) {
    throw new Error(histRes.errorMessage ?? 'Histogram calculation failed');
  }
  const hPlan = histRes.value;
  const hMatrix: unknown[][] = [
    ['分箱区间', '频数(COUNTIFS)'],
    ...hPlan.bins.map((b) => [b.label, b.count])
  ];

  const histAux = allocateAndWriteWpsAux(ws, 1, 4, hMatrix, 'histogram', '实时公式', 'IC_POC2_HIST');
  const formulaRange = ws.Range(
    ws.Cells.Item(histAux.startRow + 1, histAux.startCol + 1),
    ws.Cells.Item(histAux.startRow + hPlan.bins.length, histAux.startCol + 1)
  );
  formulaRange.Formula = hPlan.bins.map((b) => [b.countIfsFormula]);

  const histObj = ws.ChartObjects().Add(470, 16, DEFAULT_WIDTH_PT, DEFAULT_HEIGHT_PT);
  const histChart = histObj.Chart;
  histChart.ChartType = XL_COLUMN_CLUSTERED;
  histChart.SetSourceData(
    ws.Range(
      ws.Cells.Item(histAux.startRow, histAux.startCol),
      ws.Cells.Item(histAux.startRow + hPlan.bins.length, histAux.startCol + 1)
    ),
    XL_COLUMNS
  );
  histChart.ChartGroups(1).GapWidth = 0;

  applyWpsChartBaseStyle(histChart, 'PoC-2 直方图（COUNTIFS 实时分箱）', 13.5, false);
  styleWpsAxis(histChart, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true, axisTitle: '分箱区间' });
  styleWpsAxis(histChart, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, axisTitle: '频数', numberFormat: '0' });
  try { histChart.Axes(XL_VALUE).MinimumScale = 0; } catch { /* ignore */ }

  const sHist = histChart.SeriesCollection(1);
  sHist.Format.Fill.ForeColor.RGB = INK_BLUE_ORANGE_SERIES[0];
  sHist.Format.Line.Visible = 1;
  sHist.Format.Line.ForeColor.RGB = rgb(0xff, 0xff, 0xff);
  sHist.Format.Line.Weight = 1.0;
  styleWpsDataLabels(sHist, { numberFormat: '0', position: XL_LABEL_POSITION_OUTSIDE_END });

  attachWpsChartMetadata(histObj, {
    schemaVersion: 1,
    id: 'IC_POC2_HIST',
    objectModel: 'Chart',
    chartType: 'histogram',
    sourceSheet: { name: sheetName },
    sourceRange: 'A1:A11',
    auxMode: 'sameSheetRight',
    auxSheet: { name: sheetName },
    auxRange: histAux.address,
    refreshMode: 'liveFormula',
    seriesRoles: histRes.seriesRoles,
    degradedFlags: []
  });

  // 2. Boxplot (QUARTILE.INC stacked column + error bar / fallback + mean & outlier scatter)
  const boxRes = calculateBoxplot(
    [
      { name: '方案A', values: [10, 12, 13, 14, 15, 16, 17, 18, 40] },
      { name: '方案B', values: [12, 14, 16, 17, 19, 21, 22, 24] }
    ],
    { quartileMode: 'INC' }
  );
  if (!boxRes.success || !boxRes.value) {
    throw new Error(boxRes.errorMessage ?? 'Boxplot calculation failed');
  }

  const bPlan = boxRes.value;
  const bMatrix: unknown[][] = [
    ['分组', '底座(Q1)', '下箱体', '上箱体', '下须误差', '上须误差', '均值'],
    ...bPlan.groups.map((g) => [
      g.name,
      g.baseSpacer,
      g.lowerBoxHeight,
      g.upperBoxHeight,
      g.lowerWhiskerError,
      g.upperWhiskerError,
      g.mean - bPlan.baselineOffset
    ])
  ];

  const boxAux = allocateAndWriteWpsAux(ws, 14, 1, bMatrix, 'boxplot', '静态快照', 'IC_POC2_BOX');
  try {
    ws.Range(
      ws.Cells.Item(boxAux.startRow + 1, boxAux.startCol + 1),
      ws.Cells.Item(boxAux.startRow + bPlan.groups.length, boxAux.startCol + 6)
    ).NumberFormat = '0.00';
  } catch { /* ignore */ }

  const boxObj = ws.ChartObjects().Add(470, 318, DEFAULT_WIDTH_PT, DEFAULT_HEIGHT_PT);
  const boxChart = boxObj.Chart;
  boxChart.ChartType = XL_COLUMN_STACKED;
  boxChart.SetSourceData(
    ws.Range(
      ws.Cells.Item(boxAux.startRow, boxAux.startCol),
      ws.Cells.Item(boxAux.startRow + bPlan.groups.length, boxAux.startCol + 3)
    ),
    XL_COLUMNS
  );
  boxChart.ChartGroups(1).GapWidth = 110;

  applyWpsChartBaseStyle(boxChart, 'PoC-2 箱形图（QUARTILE.INC · 含均值与离群点）', 13.5, false);
  styleWpsAxis(boxChart, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
  styleWpsAxis(boxChart, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, axisTitle: '观测值' });

  const degradedFlags: string[] = [];
  const sBase = boxChart.SeriesCollection(1);
  sBase.Format.Fill.Visible = 0;
  sBase.Format.Line.Visible = 0;

  const lowErrRange = ws.Range(
    ws.Cells.Item(boxAux.startRow + 1, boxAux.startCol + 4),
    ws.Cells.Item(boxAux.startRow + bPlan.groups.length, boxAux.startCol + 4)
  );
  const highErrRange = ws.Range(
    ws.Cells.Item(boxAux.startRow + 1, boxAux.startCol + 5),
    ws.Cells.Item(boxAux.startRow + bPlan.groups.length, boxAux.startCol + 5)
  );

  try {
    sBase.ErrorBar(XL_ERROR_BAR_DIR_Y, XL_ERROR_BAR_INCLUDE_MINUS, XL_ERROR_BAR_TYPE_CUSTOM, 0, lowErrRange);
    sBase.ErrorBars.EndStyle = 1;
    sBase.ErrorBars.Format.Line.ForeColor.RGB = TITLE_COLOR;
    sBase.ErrorBars.Format.Line.Weight = 1.25;
  } catch {
    degradedFlags.push('wpsStaticOrHelperErrorBar');
  }

  const sLow = boxChart.SeriesCollection(2);
  sLow.Format.Fill.ForeColor.RGB = rgb(0x9e, 0xca, 0xe1);
  sLow.Format.Line.Visible = 1;
  sLow.Format.Line.ForeColor.RGB = INK_BLUE_ORANGE_SERIES[0];
  sLow.Format.Line.Weight = 1.25;

  const sHigh = boxChart.SeriesCollection(3);
  sHigh.Format.Fill.ForeColor.RGB = rgb(0x6b, 0xae, 0xd6);
  sHigh.Format.Line.Visible = 1;
  sHigh.Format.Line.ForeColor.RGB = INK_BLUE_ORANGE_SERIES[0];
  sHigh.Format.Line.Weight = 1.25;
  try {
    sHigh.ErrorBar(XL_ERROR_BAR_DIR_Y, XL_ERROR_BAR_INCLUDE_PLUS, XL_ERROR_BAR_TYPE_CUSTOM, highErrRange, 0);
    sHigh.ErrorBars.EndStyle = 1;
    sHigh.ErrorBars.Format.Line.ForeColor.RGB = TITLE_COLOR;
    sHigh.ErrorBars.Format.Line.Weight = 1.25;
  } catch {
    if (!degradedFlags.includes('wpsStaticOrHelperErrorBar')) {
      degradedFlags.push('wpsStaticOrHelperErrorBar');
    }
  }

  const sMean = boxChart.SeriesCollection().NewSeries();
  sMean.ChartType = XL_XY_SCATTER;
  sMean.Name = '均值';
  sMean.XValues = bPlan.groups.map((_, idx) => idx + 1);
  sMean.Values = ws.Range(
    ws.Cells.Item(boxAux.startRow + 1, boxAux.startCol + 6),
    ws.Cells.Item(boxAux.startRow + bPlan.groups.length, boxAux.startCol + 6)
  );
  try {
    sMean.MarkerStyle = XL_MARKER_STYLE_DIAMOND;
    sMean.MarkerSize = 7;
    sMean.MarkerForegroundColor = TITLE_COLOR;
    sMean.MarkerBackgroundColor = rgb(0xff, 0xff, 0xff);
  } catch { /* ignore */ }

  const outX: number[] = [];
  const outY: number[] = [];
  bPlan.groups.forEach((g, idx) => {
    g.outliers.forEach((ov) => {
      outX.push(idx + 1);
      outY.push(ov - bPlan.baselineOffset);
    });
  });

  if (outX.length > 0) {
    const sOut = boxChart.SeriesCollection().NewSeries();
    sOut.ChartType = XL_XY_SCATTER;
    sOut.Name = '离群点';
    sOut.XValues = outX;
    sOut.Values = outY;
    try {
      sOut.MarkerStyle = XL_MARKER_STYLE_CIRCLE;
      sOut.MarkerSize = 7;
      sOut.MarkerForegroundColor = ALERT_COLOR;
      sOut.MarkerBackgroundColor = ALERT_COLOR;
    } catch { /* ignore */ }
  }

  attachWpsChartMetadata(boxObj, {
    schemaVersion: 1,
    id: 'IC_POC2_BOX',
    objectModel: 'Chart',
    chartType: 'boxplot',
    sourceSheet: { name: sheetName },
    sourceRange: boxAux.address,
    auxMode: 'sameSheetRight',
    auxSheet: { name: sheetName },
    auxRange: boxAux.address,
    refreshMode: 'staticSnapshot',
    seriesRoles: boxRes.seriesRoles,
    degradedFlags
  });

  try { ws.Activate?.(); } catch { /* ignore */ }

  return `PoC-2 已在工作表「${sheetName}」生成出版级样板：直方图（${hPlan.bins.length} 箱，COUNTIFS）+ 箱形图（${bPlan.groups.length} 组，QUARTILE.INC，离群点 ${outX.length} 个）。`;
}
