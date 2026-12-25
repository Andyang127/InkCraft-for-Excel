import type { SeriesRoleEntry } from '../charts/types';
import {
  DEFAULT_HEIGHT_PT,
  DEFAULT_WIDTH_PT,
  INK_BLUE_ORANGE_SERIES,
  MUTED_DARK,
  PRIMARY_ZH_FONT,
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

const XL_BAR_CLUSTERED = 57;
const XL_XY_SCATTER = -4169;
const XL_XY_SCATTER_LINES_NO_MARKERS = 75;
const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_PRIMARY = 1;
const XL_TICK_LABEL_NEXT_TO_AXIS = 4;
const XL_TICK_LABEL_NONE = -4142;
const XL_ERROR_BAR_DIR_X = -4168;
const XL_ERROR_BAR_INCLUDE_BOTH = 1;
const XL_ERROR_BAR_TYPE_CUSTOM = -4114;
const XL_NO_CAP = 2;
const XL_COLUMNS = 2;
const XL_MARKER_STYLE_CIRCLE = 8;
const XL_MARKER_STYLE_NONE = -4142;
const XL_LABEL_POSITION_LEFT = -4131;
const XL_LABEL_POSITION_OUTSIDE_END = 2;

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
  // Live L2 batched 2D Formula write for positive & negative dumbbell deltas
  const deltaFormulas: string[][] = [0, 1, 2].map((i) => {
    const r = aux1.startRow + 1 + i;
    return [`=MAX(0,D${r}-C${r})`, `=MAX(0,C${r}-D${r})`];
  });
  ws.Range(
    ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 4),
    ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 5)
  ).Formula = deltaFormulas;

  const dumbObj = ws.ChartObjects().Add(520, 16, DEFAULT_WIDTH_PT, DEFAULT_HEIGHT_PT);
  const dumbChart = dumbObj.Chart;
  dumbChart.ChartType = XL_XY_SCATTER;
  applyWpsChartBaseStyle(dumbChart, 'PoC-3 哑铃图（区域误差线 · 单元格标签 · K 单位）', 13.5, true);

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
    sPre.ErrorBars.EndStyle = XL_NO_CAP;
    sPre.ErrorBars.Format.Line.ForeColor.RGB = MUTED_DARK;
    sPre.ErrorBars.Format.Line.Weight = 2.0;
  } catch {
    errorBarFellBack = true;
    degradedFlags.push('wpsStaticOrHelperErrorBar');
  }
  try {
    sPre.MarkerStyle = XL_MARKER_STYLE_CIRCLE;
    sPre.MarkerSize = 8;
    sPre.MarkerForegroundColor = INK_BLUE_ORANGE_SERIES[0];
    sPre.MarkerBackgroundColor = rgb(0xff, 0xff, 0xff);
  } catch { /* ignore */ }

  const sPost = dumbChart.SeriesCollection().NewSeries();
  sPost.Name = '后期值';
  sPost.XValues = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 3), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 3));
  sPost.Values = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 1), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 1));
  try {
    sPost.MarkerStyle = XL_MARKER_STYLE_CIRCLE;
    sPost.MarkerSize = 9;
    sPost.MarkerForegroundColor = rgb(0xff, 0xff, 0xff);
    sPost.MarkerBackgroundColor = INK_BLUE_ORANGE_SERIES[1];
  } catch { /* ignore */ }

  const sLabel = dumbChart.SeriesCollection().NewSeries();
  sLabel.Name = '分类标签辅助';
  sLabel.XValues = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 6), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 6));
  sLabel.Values = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol + 1), ws.Cells.Item(aux1.startRow + 3, aux1.startCol + 1));
  sLabel.MarkerStyle = XL_MARKER_STYLE_NONE;
  sLabel.HasDataLabels = true;
  try {
    const catRange = ws.Range(ws.Cells.Item(aux1.startRow + 1, aux1.startCol), ws.Cells.Item(aux1.startRow + 3, aux1.startCol));
    const dl = typeof sLabel.DataLabels === 'function' ? sLabel.DataLabels() : sLabel.DataLabels;
    const qualifiedRef = buildSheetRangeRef(sheetName, String(catRange.Address));
    dl.Format.TextFrame2.TextRange.InsertChartField(7, qualifiedRef);
    dl.ShowValue = false;
    dl.ShowRange = true;
    dl.Position = XL_LABEL_POSITION_LEFT;
    dl.Format.TextFrame2.TextRange.Font.NameFarEast = PRIMARY_ZH_FONT;
    dl.Format.TextFrame2.TextRange.Font.Name = PRIMARY_ZH_FONT;
    dl.Format.TextFrame2.TextRange.Font.Size = 9.5;
    dl.Format.TextFrame2.TextRange.Font.Bold = -1;
    dl.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = TITLE_COLOR;
  } catch {
    degradedFlags.push('wpsStaticDataLabelFallback');
  }

  // Fallback helper connector series when WPS blocks custom range-ref ErrorBar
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
    sConn.Format.Line.ForeColor.RGB = MUTED_DARK;
    sConn.Format.Line.Weight = 2.0;
    roles.push({ index: 4, role: 'referenceLine' });
  }

  // Hide helper legend entries & numeric Y axis
  try {
    if (errorBarFellBack) dumbChart.Legend.LegendEntries(4).Delete();
    dumbChart.Legend.LegendEntries(3).Delete();
  } catch { /* ignore */ }

  styleWpsAxis(dumbChart, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: true, numberFormat: '0.0,"K"' });
  styleWpsAxis(dumbChart, XL_VALUE, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: false });
  try {
    dumbChart.Axes(XL_CATEGORY).MinimumScale = 0;
    dumbChart.Axes(XL_VALUE).MinimumScale = 0.4;
    dumbChart.Axes(XL_VALUE).MaximumScale = 3.6;
    dumbChart.Axes(XL_VALUE).TickLabelPosition = XL_TICK_LABEL_NONE;
  } catch { /* ignore */ }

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
  const barObj = ws.ChartObjects().Add(520, 318, DEFAULT_WIDTH_PT, DEFAULT_HEIGHT_PT);
  const barChart = barObj.Chart;
  barChart.ChartType = XL_BAR_CLUSTERED;
  barChart.SetSourceData(
    ws.Range(ws.Cells.Item(aux2.startRow, aux2.startCol), ws.Cells.Item(aux2.startRow + 3, aux2.startCol + 1)),
    XL_COLUMNS
  );
  barChart.ChartGroups(1).GapWidth = 65;

  applyWpsChartBaseStyle(barChart, 'PoC-3 条形逆序（数值轴置顶 · M 单位格式）', 13.5, false);
  styleWpsAxis(barChart, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
  styleWpsAxis(barChart, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, numberFormat: '0.0,,"M"' });

  barChart.Axes(XL_CATEGORY).ReversePlotOrder = true;
  barChart.Axes(XL_VALUE).TickLabelPosition = XL_TICK_LABEL_NEXT_TO_AXIS;

  const sBar = barChart.SeriesCollection(1);
  sBar.Format.Fill.ForeColor.RGB = INK_BLUE_ORANGE_SERIES[0];
  sBar.Format.Line.Visible = 0;
  styleWpsDataLabels(sBar, { numberFormat: '0.0,,"M"', position: XL_LABEL_POSITION_OUTSIDE_END });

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

  try { ws.Activate?.(); } catch { /* ignore */ }

  return `PoC-3 已在工作表「${sheetName}」生成出版级样板：误差线${errorBarFellBack ? '（已自动降级为 referenceLine 辅助连线）' : '（无端帽区域引用）'} + K/M 格式 + 条形逆序置顶。`;
}
