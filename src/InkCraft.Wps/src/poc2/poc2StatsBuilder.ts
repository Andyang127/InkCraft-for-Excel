import { calculateBoxplot } from '../charts/boxplot';
import { calculateHistogram } from '../charts/histogram';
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
const XL_ERROR_BAR_DIR_Y = 1;
const XL_ERROR_BAR_INCLUDE_PLUS = 2;
const XL_ERROR_BAR_INCLUDE_MINUS = 3;
const XL_ERROR_BAR_TYPE_CUSTOM = -4114;
const XL_COLUMNS = 2;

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
  // Single batched 2D Formula write for COUNTIFS column (zero cell-by-cell loops)
  const formulaRange = ws.Range(
    ws.Cells.Item(histAux.startRow + 1, histAux.startCol + 1),
    ws.Cells.Item(histAux.startRow + hPlan.bins.length, histAux.startCol + 1)
  );
  formulaRange.Formula = hPlan.bins.map((b) => [b.countIfsFormula]);

  const histObj = ws.ChartObjects().Add(360, 20, 440, 260);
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
  histChart.HasTitle = true;
  histChart.ChartTitle.Text = 'PoC-2 直方图（COUNTIFS + 零间距传统柱形）';
  histChart.HasLegend = false;
  histChart.SeriesCollection(1).Format.Fill.ForeColor.RGB = rgb(0x1f, 0x77, 0xb4);
  histChart.SeriesCollection(1).Format.Line.ForeColor.RGB = rgb(0xff, 0xff, 0xff);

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
    ['分组', '透明底座(Q1)', '下箱体(Med-Q1)', '上箱体(Q3-Med)', '下须误差', '上须误差', '均值'],
    ...bPlan.groups.map((g) => [
      g.name,
      g.baseSpacer,
      g.lowerBoxHeight,
      g.upperBoxHeight,
      g.lowerWhiskerError,
      g.upperWhiskerError,
      g.mean
    ])
  ];

  const boxAux = allocateAndWriteWpsAux(ws, 14, 1, bMatrix, 'boxplot', '静态快照', 'IC_POC2_BOX');
  const boxObj = ws.ChartObjects().Add(360, 300, 440, 260);
  const boxChart = boxObj.Chart;
  boxChart.ChartType = XL_COLUMN_STACKED;
  boxChart.SetSourceData(
    ws.Range(
      ws.Cells.Item(boxAux.startRow, boxAux.startCol),
      ws.Cells.Item(boxAux.startRow + bPlan.groups.length, boxAux.startCol + 3)
    ),
    XL_COLUMNS
  );
  boxChart.HasTitle = true;
  boxChart.ChartTitle.Text = 'PoC-2 箱形图（QUARTILE.INC 辅助区组合图）';
  boxChart.HasLegend = false;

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
    sBase.HasErrorBars = true;
    sBase.ErrorBar(XL_ERROR_BAR_DIR_Y, XL_ERROR_BAR_INCLUDE_MINUS, XL_ERROR_BAR_TYPE_CUSTOM, 0, lowErrRange);
  } catch {
    degradedFlags.push('wpsStaticOrHelperErrorBar');
  }

  const sLow = boxChart.SeriesCollection(2);
  sLow.Format.Fill.ForeColor.RGB = rgb(0x9e, 0xca, 0xe1);
  sLow.Format.Line.ForeColor.RGB = rgb(0x1f, 0x77, 0xb4);

  const sHigh = boxChart.SeriesCollection(3);
  sHigh.Format.Fill.ForeColor.RGB = rgb(0x6b, 0xae, 0xd6);
  sHigh.Format.Line.ForeColor.RGB = rgb(0x1f, 0x77, 0xb4);
  try {
    sHigh.HasErrorBars = true;
    sHigh.ErrorBar(XL_ERROR_BAR_DIR_Y, XL_ERROR_BAR_INCLUDE_PLUS, XL_ERROR_BAR_TYPE_CUSTOM, highErrRange, 0);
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

  const outX: number[] = [];
  const outY: number[] = [];
  bPlan.groups.forEach((g, idx) => {
    g.outliers.forEach((ov) => {
      outX.push(idx + 1);
      outY.push(ov);
    });
  });

  if (outX.length > 0) {
    const sOut = boxChart.SeriesCollection().NewSeries();
    sOut.ChartType = XL_XY_SCATTER;
    sOut.Name = '离群点';
    sOut.XValues = outX;
    sOut.Values = outY;
    sOut.MarkerForegroundColor = rgb(0xd6, 0x27, 0x28);
    sOut.MarkerBackgroundColor = rgb(0xd6, 0x27, 0x28);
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

  return `PoC-2 已在工作表「${sheetName}」生成：直方图（${hPlan.bins.length} 箱，COUNTIFS）+ 箱形图（${bPlan.groups.length} 组，QUARTILE.INC，离群点 ${outX.length} 个）。`;
}
