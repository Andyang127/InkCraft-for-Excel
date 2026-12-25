import { calculateBullet } from '../charts/bullet';
import { calculateGauge } from '../charts/gauge';
import { calculateMekko } from '../charts/mekko';
import { calculatePanelLayout } from '../charts/panel';
import { calculateRose } from '../charts/rose';
import { calculateWaffle } from '../charts/waffle';
import {
  ALERT_COLOR,
  INK_BLUE_ORANGE_SERIES,
  PRIMARY_ZH_FONT,
  SUBTITLE_COLOR,
  TITLE_COLOR,
  applyWpsChartBaseStyle,
  styleWpsAxis
} from '../styling/wpsChartThemeStyler';
import {
  allocateAndWriteWpsAux,
  attachWpsChartMetadata,
  recreateWpsDemoSheet,
  rgb,
  type WpsWorkbookLike
} from './wpsAuxWriter';

const XL_DOUGHNUT = -4120;
const XL_PIE = 5;
const XL_BAR_STACKED = 58;
const XL_BAR_CLUSTERED = 57;
const XL_AREA_STACKED = 76;
const XL_RADAR_FILLED = 82;
const XL_LINE_MARKERS = 65;
const XL_PRIMARY = 1;
const XL_SECONDARY = 2;
const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_COLUMNS = 2;
const XL_ERROR_BAR_DIR_Y = 1;
const XL_ERROR_BAR_INCLUDE_BOTH = 1;
const XL_ERROR_BAR_TYPE_FIXED = 1;
const XL_TICK_LABEL_NONE = -4142;
const XL_MARKER_STYLE_CIRCLE = 8;

export function buildWpsPoc8DemoSheets(wb: WpsWorkbookLike): string {
  // Clean 2-column visual dashboard on PoC8_高风险衍生图门禁; ALL auxiliary matrices live in _InkCraft_Data (zero overlap!)
  const ws = recreateWpsDemoSheet(wb, 'PoC8_高风险衍生图门禁');
  const dataSheet = recreateWpsDemoSheet(wb, '_InkCraft_Data');
  const sheetName = String(ws.Name || 'PoC8_高风险衍生图门禁');

  try {
    ws.Cells.Item(1, 1).Value2 = '墨语 · InkCraft — PoC-8 高风险衍生图出版级门禁画板（辅助数据均位于 _InkCraft_Data，画布零遮挡）';
    ws.Cells.Item(1, 1).Font.Name = PRIMARY_ZH_FONT;
    ws.Cells.Item(1, 1).Font.Size = 12;
    ws.Cells.Item(1, 1).Font.Bold = true;
    ws.Cells.Item(1, 1).Font.Color = TITLE_COLOR;
  } catch { /* ignore */ }

  const waffleSummary = buildWpsWaffle(wb, dataSheet);
  buildWpsGauge(ws, dataSheet, sheetName);
  buildWpsBullet(ws, dataSheet, sheetName);
  buildWpsMekko(ws, dataSheet, sheetName);
  buildWpsRose(ws, dataSheet, sheetName);
  buildWpsPanelGroup(ws, dataSheet, sheetName);

  try { ws.Activate?.(); } catch { /* ignore */ }

  return `PoC-8 全部 6 项高风险衍生图已按出版级规范生成于「${sheetName}」画板与「_InkCraft_Data」（含 ${waffleSummary}，辅助区与图表零遮挡）。`;
}

function buildWpsGauge(ws: any, dataSheet: any, sheetName: string): void {
  const res = calculateGauge({ current: 74, min: 0, max: 100, thresholds: [60, 80], pointerWidth: 2 });
  const plan = res.value!;
  const labels = ['差', '中', '优', '隐藏下半圆'];
  const matrix: unknown[][] = [
    ['表盘段', '圆环表盘', '指针饼图'],
    ...labels.map((lbl, i) => [lbl, plan.donutSlices[i], i < 3 ? plan.pointerSlices[i] : ''])
  ];

  const aux = allocateAndWriteWpsAux(dataSheet, 1, 13, matrix, 'gauge', '静态快照', 'IC_POC8_GAUGE');
  const obj = ws.ChartObjects().Add(18, 36, 440, 272);
  const ch = obj.Chart;
  ch.ChartType = XL_DOUGHNUT;
  applyWpsChartBaseStyle(ch, 'PoC-8 #1 仪表盘（KPI 达成 74 / 100）', 13.5, false);

  const sDial = ch.SeriesCollection().NewSeries();
  sDial.Name = '表盘';
  sDial.Values = dataSheet.Range(dataSheet.Cells.Item(aux.startRow + 1, aux.startCol + 1), dataSheet.Cells.Item(aux.startRow + 4, aux.startCol + 1));
  ch.ChartGroups(1).FirstSliceAngle = 270;
  ch.ChartGroups(1).DoughnutHoleSize = 62;

  const colors = [rgb(0xd5, 0x5e, 0x00), rgb(0xf0, 0xe4, 0x42), rgb(0x00, 0x9e, 0x73)];
  colors.forEach((c, idx) => {
    const pt = sDial.Points(idx + 1);
    pt.Format.Fill.ForeColor.RGB = c;
    pt.Format.Line.Visible = 1;
    pt.Format.Line.ForeColor.RGB = rgb(0xff, 0xff, 0xff);
    pt.Format.Line.Weight = 1.5;
  });
  sDial.Points(4).Format.Fill.Visible = 0;
  sDial.Points(4).Format.Line.Visible = 0;

  const sPtr = ch.SeriesCollection().NewSeries();
  sPtr.Name = '指针';
  sPtr.Values = dataSheet.Range(dataSheet.Cells.Item(aux.startRow + 1, aux.startCol + 2), dataSheet.Cells.Item(aux.startRow + 3, aux.startCol + 2));
  sPtr.AxisGroup = XL_SECONDARY;
  sPtr.ChartType = XL_PIE;
  ch.ChartGroups(2).FirstSliceAngle = 270;
  sPtr.Points(1).Format.Fill.Visible = 0;
  sPtr.Points(1).Format.Line.Visible = 0;
  sPtr.Points(2).Format.Fill.ForeColor.RGB = TITLE_COLOR;
  sPtr.Points(2).Format.Line.Visible = 0;
  sPtr.Points(3).Format.Fill.Visible = 0;
  sPtr.Points(3).Format.Line.Visible = 0;

  try {
    const tb = ch.Shapes.AddTextbox(1, 140, 166, 160, 68);
    tb.Fill.Visible = 0;
    tb.Line.Visible = 0;
    tb.TextFrame2.MarginTop = 0;
    tb.TextFrame2.MarginBottom = 0;
    tb.TextFrame2.TextRange.Text = '74%\n当前达成（0~100）';
    tb.TextFrame2.TextRange.ParagraphFormat.Alignment = 2;
    tb.TextFrame2.TextRange.Font.NameFarEast = PRIMARY_ZH_FONT;
    tb.TextFrame2.TextRange.Font.Name = PRIMARY_ZH_FONT;
    tb.TextFrame2.TextRange.Font.Size = 9;
    tb.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = SUBTITLE_COLOR;
    tb.TextFrame2.TextRange.Lines(1).Font.Size = 20;
    tb.TextFrame2.TextRange.Lines(1).Font.Bold = -1;
    tb.TextFrame2.TextRange.Lines(1).Font.Fill.ForeColor.RGB = TITLE_COLOR;
  } catch { /* ignore if WPS restricts chart textbox */ }

  attachWpsChartMetadata(obj, {
    schemaVersion: 1,
    id: 'IC_POC8_GAUGE',
    objectModel: 'Chart',
    chartType: 'gauge',
    sourceSheet: { name: sheetName },
    sourceRange: aux.address,
    auxMode: 'dedicatedSheet',
    auxSheet: { name: dataSheet.Name },
    auxRange: aux.address,
    refreshMode: 'staticSnapshot',
    seriesRoles: res.seriesRoles,
    degradedFlags: []
  });
}

function buildWpsBullet(ws: any, dataSheet: any, sheetName: string): void {
  const res = calculateBullet([
    { name: '营收达成', actual: 78, target: 85, poor: 60, medium: 80, good: 100 },
    { name: '毛利达成', actual: 92, target: 88, poor: 60, medium: 80, good: 100 }
  ]);
  const plan = res.value!;
  const rawKpis = [
    { poor: 60, medium: 80, good: 100 },
    { poor: 60, medium: 80, good: 100 }
  ];
  const matrix: unknown[][] = [
    ['KPI', '差', '中', '优', '实际值', '目标值', '上限_差', '上限_中', '上限_优'],
    ...plan.rows.map((r, i) => [r.name, r.band1Width, r.band2Width, r.band3Width, r.actual, r.target, rawKpis[i].poor, rawKpis[i].medium, rawKpis[i].good])
  ];

  const aux = allocateAndWriteWpsAux(dataSheet, 1, 18, matrix, 'bullet', '实时公式', 'IC_POC8_BULLET');
  const colPoor = colIndexToLetter(aux.startCol + 6);
  const colMed = colIndexToLetter(aux.startCol + 7);
  const colGood = colIndexToLetter(aux.startCol + 8);
  dataSheet.Range(
    dataSheet.Cells.Item(aux.startRow + 1, aux.startCol + 1),
    dataSheet.Cells.Item(aux.startRow + plan.rows.length, aux.startCol + 3)
  ).Formula = plan.rows.map((_, i) => {
    const rr = aux.startRow + 1 + i;
    return [`=${colPoor}${rr}`, `=MAX(0,${colMed}${rr}-${colPoor}${rr})`, `=MAX(0,${colGood}${rr}-${colMed}${rr})`];
  });
  const obj = ws.ChartObjects().Add(476, 36, 440, 272);
  const ch = obj.Chart;
  ch.ChartType = XL_BAR_STACKED;
  ch.SetSourceData(
    dataSheet.Range(dataSheet.Cells.Item(aux.startRow, aux.startCol), dataSheet.Cells.Item(aux.startRow + plan.rows.length, aux.startCol + 5)),
    XL_COLUMNS
  );

  applyWpsChartBaseStyle(ch, 'PoC-8 #2 子弹图（灰阶区间 · 深柱实际 · 红标目标）', 13.5, false);
  styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
  styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, numberFormat: '0' });

  ch.ChartGroups(1).GapWidth = 45;
  ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = rgb(0xbf, 0xbf, 0xbf);
  ch.SeriesCollection(2).Format.Fill.ForeColor.RGB = rgb(0xd9, 0xd9, 0xd9);
  ch.SeriesCollection(3).Format.Fill.ForeColor.RGB = rgb(0xef, 0xef, 0xef);
  for (let b = 1; b <= 3; b++) ch.SeriesCollection(b).Format.Line.Visible = 0;

  const sAct = ch.SeriesCollection(4);
  sAct.AxisGroup = XL_SECONDARY;
  sAct.ChartType = XL_BAR_CLUSTERED;
  sAct.Format.Fill.ForeColor.RGB = TITLE_COLOR;
  sAct.Format.Line.Visible = 0;

  const degradedFlags: string[] = [];
  const sTgt = ch.SeriesCollection(5);
  sTgt.AxisGroup = XL_SECONDARY;
  sTgt.ChartType = XL_BAR_CLUSTERED;
  sTgt.Format.Fill.Visible = 0;
  sTgt.Format.Line.Visible = 0;
  try {
    sTgt.ErrorBar(XL_ERROR_BAR_DIR_Y, XL_ERROR_BAR_INCLUDE_BOTH, XL_ERROR_BAR_TYPE_FIXED, 0.01, 0.01);
    sTgt.ErrorBars.EndStyle = 1;
    sTgt.ErrorBars.Format.Line.ForeColor.RGB = ALERT_COLOR;
    sTgt.ErrorBars.Format.Line.Weight = 3.0;
  } catch {
    sTgt.Format.Line.Visible = 1;
    sTgt.Format.Line.ForeColor.RGB = ALERT_COLOR;
    sTgt.Format.Line.Weight = 2;
    degradedFlags.push('wpsStaticOrHelperErrorBar');
  }

  ch.ChartGroups(2).Overlap = 100;
  ch.ChartGroups(2).GapWidth = 180;
  ch.Axes(XL_VALUE, XL_PRIMARY).MinimumScale = 0;
  ch.Axes(XL_VALUE, XL_PRIMARY).MaximumScale = plan.axisMax;
  ch.Axes(XL_VALUE, XL_SECONDARY).MinimumScale = 0;
  ch.Axes(XL_VALUE, XL_SECONDARY).MaximumScale = plan.axisMax;
  ch.Axes(XL_VALUE, XL_SECONDARY).TickLabelPosition = XL_TICK_LABEL_NONE;
  try {
    ch.Axes(XL_VALUE, XL_SECONDARY).Format.Line.Visible = 0;
    ch.Axes(XL_VALUE, XL_SECONDARY).MajorTickMark = -4142;
  } catch { /* ignore */ }

  attachWpsChartMetadata(obj, {
    schemaVersion: 1,
    id: 'IC_POC8_BULLET',
    objectModel: 'Chart',
    chartType: 'bullet',
    sourceSheet: { name: sheetName },
    sourceRange: aux.address,
    auxMode: 'dedicatedSheet',
    auxSheet: { name: dataSheet.Name },
    auxRange: aux.address,
    refreshMode: 'liveFormula',
    seriesRoles: res.seriesRoles,
    degradedFlags
  });
}

function buildWpsMekko(ws: any, dataSheet: any, sheetName: string): void {
  const res = calculateMekko([
    { name: '华东', width: 45, height: 82 },
    { name: '华南', width: 35, height: 64 },
    { name: '华北', width: 20, height: 91 }
  ]);
  const plan = res.value!;
  const cols = plan.categories.length + 1;
  const matrix: unknown[][] = [
    ['', ...plan.categories.map((c) => c.name)],
    ...plan.matrixRows.map((row, idx) => [`${idx + 1}%`, ...row])
  ];

  const aux = allocateAndWriteWpsAux(dataSheet, 1, 26, matrix, 'mekko', '静态快照', 'IC_POC8_MEKKO');
  const obj = ws.ChartObjects().Add(18, 326, 440, 275);
  const ch = obj.Chart;
  ch.ChartType = XL_AREA_STACKED;
  ch.SetSourceData(
    dataSheet.Range(dataSheet.Cells.Item(aux.startRow, aux.startCol), dataSheet.Cells.Item(aux.startRow + plan.matrixRows.length, aux.startCol + cols - 1)),
    XL_COLUMNS
  );

  applyWpsChartBaseStyle(ch, 'PoC-8 #3 不等宽柱 Mekko（宽=份额% · 高=指标）', 13.5, true);
  styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
  styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, axisTitle: '指标值', numberFormat: '0' });
  try {
    ch.Axes(XL_CATEGORY).TickLabelSpacing = 20;
    ch.Axes(XL_CATEGORY).TickMarkSpacing = 20;
    ch.Axes(XL_VALUE).MinimumScale = 0;
  } catch { /* ignore */ }

  plan.categories.forEach((_, idx) => {
    const s = ch.SeriesCollection(idx + 1);
    s.Format.Fill.ForeColor.RGB = INK_BLUE_ORANGE_SERIES[idx % INK_BLUE_ORANGE_SERIES.length];
    s.Format.Line.Visible = 0;
  });

  attachWpsChartMetadata(obj, {
    schemaVersion: 1,
    id: 'IC_POC8_MEKKO',
    objectModel: 'Chart',
    chartType: 'mekko',
    sourceSheet: { name: sheetName },
    sourceRange: aux.address,
    auxMode: 'dedicatedSheet',
    auxSheet: { name: dataSheet.Name },
    auxRange: aux.address,
    refreshMode: 'staticSnapshot',
    seriesRoles: res.seriesRoles,
    degradedFlags: []
  });
}

function buildWpsRose(ws: any, dataSheet: any, sheetName: string): void {
  const res = calculateRose(
    [
      { name: 'Q1', value: 100 },
      { name: 'Q2', value: 64 },
      { name: 'Q3', value: 144 },
      { name: 'Q4', value: 81 }
    ],
    { scaling: 'area', totalVertices: 360 }
  );
  const plan = res.value!;
  const matrix: unknown[][] = [
    ['', ...plan.sectors.map((s) => s.name)],
    ...plan.vertices.map((v) => [
      v.label,
      ...plan.sectors.map((_, sIdx) => (sIdx === v.sectorIndex ? v.radius : 0))
    ])
  ];

  const aux = allocateAndWriteWpsAux(dataSheet, 1, 32, matrix, 'rose', '静态快照', 'IC_POC8_ROSE');
  const obj = ws.ChartObjects().Add(476, 326, 440, 275);
  const ch = obj.Chart;
  ch.ChartType = XL_RADAR_FILLED;
  const labelRange = dataSheet.Range(dataSheet.Cells.Item(aux.startRow + 1, aux.startCol), dataSheet.Cells.Item(aux.startRow + plan.vertices.length, aux.startCol));
  for (let s = 0; s < plan.sectors.length; s++) {
    const ser = ch.SeriesCollection().NewSeries();
    ser.Name = dataSheet.Cells.Item(aux.startRow, aux.startCol + 1 + s);
    ser.XValues = labelRange;
    ser.Values = dataSheet.Range(
      dataSheet.Cells.Item(aux.startRow + 1, aux.startCol + 1 + s),
      dataSheet.Cells.Item(aux.startRow + plan.vertices.length, aux.startCol + 1 + s)
    );
    ser.Format.Fill.ForeColor.RGB = INK_BLUE_ORANGE_SERIES[s % INK_BLUE_ORANGE_SERIES.length];
    ser.Format.Line.Visible = 0;
  }

  applyWpsChartBaseStyle(ch, 'PoC-8 #4 南丁格尔玫瑰图（360 点面积比例扇面）', 13.5, true);
  styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });
  try {
    ch.Axes(XL_VALUE).TickLabelPosition = XL_TICK_LABEL_NONE;
    ch.ChartGroups(1).HasRadarAxisLabels = true;
    ch.ChartGroups(1).RadarAxisLabels.Font.Name = PRIMARY_ZH_FONT;
    ch.ChartGroups(1).RadarAxisLabels.Font.Size = 9.5;
    ch.ChartGroups(1).RadarAxisLabels.Font.Bold = true;
    ch.ChartGroups(1).RadarAxisLabels.Font.Color = TITLE_COLOR;
  } catch { /* ignore */ }

  attachWpsChartMetadata(obj, {
    schemaVersion: 1,
    id: 'IC_POC8_ROSE',
    objectModel: 'Chart',
    chartType: 'rose',
    sourceSheet: { name: sheetName },
    sourceRange: aux.address,
    auxMode: 'dedicatedSheet',
    auxSheet: { name: dataSheet.Name },
    auxRange: aux.address,
    refreshMode: 'staticSnapshot',
    seriesRoles: res.seriesRoles,
    degradedFlags: []
  });
}

function buildWpsPanelGroup(ws: any, dataSheet: any, sheetName: string): void {
  const xValues = [1, 2, 3, 4];
  const series = [
    { name: '华东', values: [10, 20, 30, 40] },
    { name: '华北', values: [5, 15, 25, 35] },
    { name: '华南', values: [12, 22, 18, 50] },
    { name: '西南', values: [8, 9, 11, 14] }
  ];
  const res = calculatePanelLayout(xValues, series, 2, 214, 158, 12);
  const plan = res.value!;

  const matrix: unknown[][] = [
    ['季度', ...series.map((s) => s.name)],
    ...xValues.map((_, r) => [`Q${r + 1}`, ...series.map((s) => s.values[r])])
  ];
  const aux = allocateAndWriteWpsAux(dataSheet, 1, 39, matrix, 'panel', '实时公式', plan.groupId);

  plan.subplots.forEach((sp, idx) => {
    const obj = ws.ChartObjects().Add(18 + sp.leftPt, 620 + sp.topPt, sp.widthPt, sp.heightPt);
    const ch = obj.Chart;
    ch.ChartType = XL_LINE_MARKERS;
    const s = ch.SeriesCollection().NewSeries();
    s.Name = sp.name;
    s.XValues = dataSheet.Range(dataSheet.Cells.Item(aux.startRow + 1, aux.startCol), dataSheet.Cells.Item(aux.startRow + xValues.length, aux.startCol));
    s.Values = dataSheet.Range(dataSheet.Cells.Item(aux.startRow + 1, aux.startCol + 1 + idx), dataSheet.Cells.Item(aux.startRow + xValues.length, aux.startCol + 1 + idx));
    try {
      s.Format.Line.ForeColor.RGB = INK_BLUE_ORANGE_SERIES[0];
      s.Format.Line.Weight = 2.0;
      s.MarkerStyle = XL_MARKER_STYLE_CIRCLE;
      s.MarkerSize = 5;
      s.MarkerForegroundColor = rgb(0xff, 0xff, 0xff);
      s.MarkerBackgroundColor = INK_BLUE_ORANGE_SERIES[0];
    } catch { /* ignore */ }

    applyWpsChartBaseStyle(ch, `PoC-8 #6 面板 · ${sp.name}`, 11.0, false);
    styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
    styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, numberFormat: '0' });
    ch.Axes(XL_VALUE).MinimumScale = plan.yMin;
    ch.Axes(XL_VALUE).MaximumScale = plan.yMax;

    attachWpsChartMetadata(obj, {
      schemaVersion: 1,
      id: `${plan.groupId}_${idx + 1}`,
      objectModel: 'ChartGroup',
      chartType: 'panel',
      groupId: plan.groupId,
      sourceSheet: { name: sheetName },
      sourceRange: aux.address,
      auxMode: 'dedicatedSheet',
      auxSheet: { name: dataSheet.Name },
      auxRange: aux.address,
      refreshMode: 'liveFormula',
      seriesRoles: res.seriesRoles,
      degradedFlags: []
    });
  });
}

function buildWpsWaffle(wb: WpsWorkbookLike, dataSheet: any): string {
  const res = calculateWaffle(0.125);
  const plan = res.value!;
  try {
    dataSheet.Cells.Item(1, 1).Value2 = `PoC-8 #5 华夫饼图：达成率 12.5%（高亮 ${plan.highlightCount} / 100 格，左下起填）`;
    dataSheet.Cells.Item(1, 1).Font.Name = PRIMARY_ZH_FONT;
    dataSheet.Cells.Item(1, 1).Font.Size = 11;
    dataSheet.Cells.Item(1, 1).Font.Bold = true;
    dataSheet.Cells.Item(1, 1).Font.Color = TITLE_COLOR;
  } catch { /* ignore */ }

  const aux = allocateAndWriteWpsAux(dataSheet, 3, 1, plan.grid, 'waffle', '静态快照', 'IC_POC8_WAFFLE', true);

  const gridRange = dataSheet.Range(
    dataSheet.Cells.Item(aux.startRow, aux.startCol),
    dataSheet.Cells.Item(aux.startRow + 9, aux.startCol + 9)
  );
  gridRange.RowHeight = 18;
  gridRange.ColumnWidth = 2.6;
  gridRange.NumberFormat = ';;;';
  gridRange.Interior.Color = rgb(0xe9, 0xec, 0xef);
  gridRange.Borders.Color = rgb(0xff, 0xff, 0xff);
  gridRange.Borders.Weight = 2;

  gridRange.FormatConditions.Delete();
  const fc = gridRange.FormatConditions.Add(1, 8, plan.highlightCount);
  fc.Interior.Color = INK_BLUE_ORANGE_SERIES[0];

  wb.Names.Add('_InkCraft_Range_IC_POC8_WAFFLE', gridRange);
  return `华夫饼 12.5% → ${plan.highlightCount} 格于 _InkCraft_Data`;
}

function colIndexToLetter(colIndex: number): string {
  let result = '';
  let n = colIndex;
  while (n > 0) {
    n--;
    result = String.fromCharCode(65 + (n % 26)) + result;
    n = Math.floor(n / 26);
  }
  return result;
}
