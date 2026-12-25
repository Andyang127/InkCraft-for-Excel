import type { SeriesRoleEntry } from '../charts/types';
import {
  allocateAndWriteWpsAux,
  attachWpsChartMetadata,
  buildSheetRangeRef,
  recreateWpsDemoSheet,
  rgb,
  type WpsWorkbookLike
} from './wpsAuxWriter';

const XL_BAR_CLUSTERED = 57;
const XL_XY_SCATTER = -4169;
const XL_XY_SCATTER_LINES_NO_MARKERS = 75;
const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_TICK_LABEL_NEXT_TO_AXIS = 4;
const XL_ERROR_BAR_DIR_X = -4168;
const XL_ERROR_BAR_INCLUDE_BOTH = 1;
const XL_ERROR_BAR_TYPE_CUSTOM = -4114;
const XL_COLUMNS = 2;

export function buildWpsPoc3DemoSheet(wb: WpsWorkbookLike): string {
  const ws = recreateWpsDemoSheet(wb, 'PoC3_原语与格式验证');
  const sheetName = String(ws.Name || 'PoC3_原语与格式验证');

  // 1. Dumbbell (Scatter + custom range-ref horizontal error bars with automatic WPS helper-series fallback)
  const dumbMatrix: unknown[][] = [
    ['项目', 'Y索引', '前期值', '后期值', '正误差', '负误差', '标签X'],
    ['华东', 1, 120000, 165000, 45000, 0, 0],
    ['华北', 2, 180000, 145000, 0, 35000, 0],
    ['华南', 3, 95000, 140000, 45000, 0, 0]
  ];
  const aux1 = allocateAndWriteWpsAux(ws, 1, 1, dumbMatrix, 'dumbbell_poc3', '实时公式', 'IC_POC3_DUMB');

  const dumbObj = ws.ChartObjects().Add(480, 20, 440, 250);
  const dumbChart = dumbObj.Chart;
  dumbChart.ChartType = XL_XY_SCATTER;
  dumbChart.HasTitle = true;
  dumbChart.ChartTitle.Text = 'PoC-3 哑铃图（区域误差线/降级连线 + 单元格值标签 + K 单位）';

  const degradedFlags: string[] = [];
  const roles: SeriesRoleEntry[] = [
    { index: 1, role: 'primary' },
    { index: 2, role: 'accent' },
    { index: 3, role: 'labelHelper' }
  ];

  const sPre = dumbChart.SeriesCollection().NewSeries();
  sPre.Name = '前期值';
  sPre.XValues = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 2), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 2));
  sPre.Values = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 1), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 1));

  const plusRng = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 4), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 4));
  const minusRng = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 5), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 5));

  let errorBarFellBack = false;
  try {
    // Do NOT toggle sPre.HasErrorBars = true first (adds spurious default Y ±1 error bar on XYScatter!)
    sPre.ErrorBar(XL_ERROR_BAR_DIR_X, XL_ERROR_BAR_INCLUDE_BOTH, XL_ERROR_BAR_TYPE_CUSTOM, plusRng, minusRng);
  } catch {
    errorBarFellBack = true;
    degradedFlags.push('wpsStaticOrHelperErrorBar');
  }

  const sPost = dumbChart.SeriesCollection().NewSeries();
  sPost.Name = '后期值';
  sPost.XValues = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 3), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 3));
  sPost.Values = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 1), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 1));

  const sLabel = dumbChart.SeriesCollection().NewSeries();
  sLabel.Name = '分类标签辅助';
  sLabel.XValues = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 6), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 6));
  sLabel.Values = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 1), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 1));
  sLabel.MarkerStyle = -4142;
  sLabel.HasDataLabels = true;
  try {
    const catRange = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol), ws.Cells.Item(aux1.startRow + 3, aux1.startCol));
    const dl = typeof sLabel.DataLabels === 'function' ? sLabel.DataLabels() : sLabel.DataLabels;
    const qualifiedRef = buildSheetRangeRef(sheetName, String(catRange.Address));
    dl.Format.TextFrame2.TextRange.InsertChartField(7, qualifiedRef);
    dl.ShowValue = false;
    dl.ShowRange = true;
  } catch {
    degradedFlags.push('wpsStaticDataLabelFallback');
  }

  // Fallback helper connector series when WPS blocks custom range-ref ErrorBar: write gap-separated rows into an aux range (avoid JS null array coercion to 0!)
  if (errorBarFellBack) {
    const connMatrix: unknown[][] = [
      ['连线X', '连线Y'],
      [120000, 1],
      [165000, 1],
      ['', ''],
      [180000, 2],
      [145000, 2],
      ['', ''],
      [95000, 3],
      [140000, 3]
    ];
    const connAux = allocateAndWriteWpsAux(ws, 1, aux1.startCol + aux1.cols + 2, connMatrix, 'dumbbell_conn', '静态快照', 'IC_POC3_DUMB_CONN');
    const sConn = dumbChart.SeriesCollection().NewSeries();
    sConn.Name = '差值连线辅助';
    sConn.ChartType = XL_XY_SCATTER_LINES_NO_MARKERS;
    sConn.XValues = ws.Range(ws.Cells.Item(connAux.startRow + 1, connAux.startCol), ws.Cells.Item(connAux.startRow + 8, connAux.startCol));
    sConn.Values = ws.Range(ws.Cells.Item(connAux.startRow + 1, connAux.startCol + 1), ws.Cells.Item(connAux.startRow + 8, connAux.startCol + 1));
    sConn.Format.Line.ForeColor.RGB = rgb(0x8b, 0x94, 0x9e);
    roles.push({ index: 4, role: 'referenceLine' });
  }

  dumbChart.Axes(XL_CATEGORY).TickLabels.NumberFormat = '0.0,"K"';

  attachWpsChartMetadata(dumbObj, {
    schemaVersion: 1,
    id: 'IC_POC3_DUMB',
    objectModel: 'Chart',
    chartType: 'dumbbell',
    sourceSheet: { name: sheetName },
    sourceRange: aux1.address,
    auxMode: 'sameSheetRight',
    auxSheet: { name: sheetName },
    auxRange: aux1.address,
    refreshMode: errorBarFellBack ? 'staticSnapshot' : 'liveFormula',
    seriesRoles: roles,
    degradedFlags
  });

  // 2. Reversed Bar Chart (Spec §5.1: ReversePlotOrder=true + NextToAxis, NEVER High, + M format)
  const barMatrix: unknown[][] = [
    ['区域', '年销售额'],
    ['Top 1 华东', 12500000],
    ['Top 2 华南', 9800000],
    ['Top 3 华北', 7400000]
  ];
  const aux2 = allocateAndWriteWpsAux(ws, 10, 1, barMatrix, 'bar_reverse_poc3', '实时公式', 'IC_POC3_BAR');
  const barObj = ws.ChartObjects().Add(480, 290, 440, 240);
  const barChart = barObj.Chart;
  barChart.ChartType = XL_BAR_CLUSTERED;
  barChart.SetSourceData(
    ws.Range(ws.Cells.Item(aux2.startRow, aux2.startCol), ws.Cells.Item(aux2.startRow + 3, aux2.startCol + 1)),
    XL_COLUMNS
  );
  barChart.HasTitle = true;
  barChart.ChartTitle.Text = 'PoC-3 条形逆序（轴自动置顶 + M 单位格式）';
  barChart.HasLegend = false;

  barChart.Axes(XL_CATEGORY).ReversePlotOrder = true;
  barChart.Axes(XL_VALUE).TickLabelPosition = XL_TICK_LABEL_NEXT_TO_AXIS;
  barChart.Axes(XL_VALUE).TickLabels.NumberFormat = '0.0,,"M"';

  attachWpsChartMetadata(barObj, {
    schemaVersion: 1,
    id: 'IC_POC3_BAR',
    objectModel: 'Chart',
    chartType: 'bar_reverse',
    sourceSheet: { name: sheetName },
    sourceRange: aux2.address,
    auxMode: 'sameSheetRight',
    auxSheet: { name: sheetName },
    auxRange: aux2.address,
    refreshMode: 'liveFormula',
    seriesRoles: [{ index: 1, role: 'primary' }],
    degradedFlags: []
  });

  return `PoC-3 已在工作表「${sheetName}」生成：误差线${errorBarFellBack ? '（已自动降级为 referenceLine 辅助连线）' : '（区域引用）'} + K/M 格式 + 条形逆序置顶验证。`;
}
