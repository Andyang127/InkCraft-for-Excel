import { calculateBullet } from '../charts/bullet';
import { calculateGauge } from '../charts/gauge';
import { calculateMekko } from '../charts/mekko';
import { calculatePanelLayout } from '../charts/panel';
import { calculateRose } from '../charts/rose';
import { calculateWaffle } from '../charts/waffle';
import {
  allocateAndWriteWpsAux,
  attachWpsChartMetadata,
  getOrCreateWpsSheet,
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
const XL_LINE = 4;
const XL_PRIMARY = 1;
const XL_SECONDARY = 2;
const XL_VALUE = 2;
const XL_COLUMNS = 2;
const XL_ERROR_BAR_DIR_Y = 1;
const XL_ERROR_BAR_INCLUDE_BOTH = 1;
const XL_ERROR_BAR_TYPE_FIXED = 1;

export function buildWpsPoc8DemoSheets(wb: WpsWorkbookLike): string {
  const ws = recreateWpsDemoSheet(wb, 'PoC8_高风险衍生图门禁');
  const sheetName = String(ws.Name || 'PoC8_高风险衍生图门禁');

  buildWpsGauge(ws, sheetName);
  buildWpsBullet(ws, sheetName);
  buildWpsMekko(ws, sheetName);
  buildWpsRose(ws, sheetName);
  buildWpsPanelGroup(ws, sheetName);
  const waffleSummary = buildWpsWaffle(wb);

  return `PoC-8 全部 6 项高风险衍生图已在「${sheetName}」与「_InkCraft_Data」生成完成（含 ${waffleSummary}）。`;
}

function buildWpsGauge(ws: any, sheetName: string): void {
  const res = calculateGauge({ current: 74, min: 0, max: 100, thresholds: [60, 80], pointerWidth: 2 });
  const plan = res.value!;
  const labels = ['差', '中', '优', '隐藏下半圆'];
  const matrix: unknown[][] = [
    ['表盘段', '圆环表盘', '指针饼图'],
    ...labels.map((lbl, i) => [lbl, plan.donutSlices[i], i < 3 ? plan.pointerSlices[i] : ''])
  ];

  const aux = allocateAndWriteWpsAux(ws, 1, 1, matrix, 'gauge', '静态快照', 'IC_POC8_GAUGE');
  const obj = ws.ChartObjects().Add(20, 140, 360, 220);
  const ch = obj.Chart;
  ch.ChartType = XL_DOUGHNUT;
  ch.HasTitle = true;
  ch.ChartTitle.Text = 'PoC-8 #1 仪表盘（74 / 100，3 段语义色）';
  ch.HasLegend = false;

  const sDial = ch.SeriesCollection().NewSeries();
  sDial.Name = '表盘';
  sDial.Values = ws.Range(ws.Cells.Item(aux.startRow + 1, aux.startCol + 1), ws.Cells.Item(aux.startRow + 4, aux.startCol + 1));
  ch.ChartGroups(1).FirstSliceAngle = 270;
  ch.ChartGroups(1).DoughnutHoleSize = 62;

  const colors = [rgb(0xd5, 0x5e, 0x00), rgb(0xf0, 0xe4, 0x42), rgb(0x00, 0x9e, 0x73)];
  colors.forEach((c, idx) => {
    sDial.Points(idx + 1).Format.Fill.ForeColor.RGB = c;
  });
  sDial.Points(4).Format.Fill.Visible = 0;
  sDial.Points(4).Format.Line.Visible = 0;

  const sPtr = ch.SeriesCollection().NewSeries();
  sPtr.Name = '指针';
  sPtr.Values = ws.Range(ws.Cells.Item(aux.startRow + 1, aux.startCol + 2), ws.Cells.Item(aux.startRow + 3, aux.startCol + 2));
  sPtr.AxisGroup = XL_SECONDARY;
  sPtr.ChartType = XL_PIE;
  ch.ChartGroups(2).FirstSliceAngle = 270;
  sPtr.Points(1).Format.Fill.Visible = 0;
  sPtr.Points(1).Format.Line.Visible = 0;
  sPtr.Points(2).Format.Fill.ForeColor.RGB = rgb(0x1f, 0x23, 0x28);
  sPtr.Points(3).Format.Fill.Visible = 0;
  sPtr.Points(3).Format.Line.Visible = 0;

  attachWpsChartMetadata(obj, {
    schemaVersion: 1,
    id: 'IC_POC8_GAUGE',
    objectModel: 'Chart',
    chartType: 'gauge',
    sourceSheet: { name: sheetName },
    sourceRange: aux.address,
    auxMode: 'sameSheetRight',
    auxSheet: { name: sheetName },
    auxRange: aux.address,
    refreshMode: 'staticSnapshot',
    seriesRoles: res.seriesRoles,
    degradedFlags: []
  });
}

function buildWpsBullet(ws: any, sheetName: string): void {
  const res = calculateBullet([
    { name: '营收达成', actual: 78, target: 85, poor: 60, medium: 80, good: 100 },
    { name: '毛利达成', actual: 92, target: 88, poor: 60, medium: 80, good: 100 }
  ]);
  const plan = res.value!;
  const matrix: unknown[][] = [
    ['KPI', '差', '中', '优', '实际值', '目标值'],
    ...plan.rows.map((r) => [r.name, r.band1Width, r.band2Width, r.band3Width, r.actual, r.target])
  ];

  const aux = allocateAndWriteWpsAux(ws, 1, 6, matrix, 'bullet', '实时公式', 'IC_POC8_BULLET');
  const obj = ws.ChartObjects().Add(400, 140, 380, 220);
  const ch = obj.Chart;
  ch.ChartType = XL_BAR_STACKED;
  ch.SetSourceData(
    ws.Range(ws.Cells.Item(aux.startRow, aux.startCol), ws.Cells.Item(aux.startRow + plan.rows.length, aux.startCol + 5)),
    XL_COLUMNS
  );
  ch.HasTitle = true;
  ch.ChartTitle.Text = 'PoC-8 #2 子弹图（累计差分灰阶 + 次轴实际 + 目标竖线）';
  ch.HasLegend = false;

  ch.ChartGroups(1).GapWidth = 40;
  ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = rgb(0xbf, 0xbf, 0xbf);
  ch.SeriesCollection(2).Format.Fill.ForeColor.RGB = rgb(0xd9, 0xd9, 0xd9);
  ch.SeriesCollection(3).Format.Fill.ForeColor.RGB = rgb(0xef, 0xef, 0xef);

  const sAct = ch.SeriesCollection(4);
  sAct.AxisGroup = XL_SECONDARY;
  sAct.ChartType = XL_BAR_CLUSTERED;
  sAct.Format.Fill.ForeColor.RGB = rgb(0x1f, 0x23, 0x28);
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
    sTgt.ErrorBars.Format.Line.ForeColor.RGB = rgb(0xd6, 0x27, 0x28);
    sTgt.ErrorBars.Format.Line.Weight = 2.5;
  } catch {
    // Fallback visual marker so Target never disappears silently if WPS ErrorBar throws
    sTgt.Format.Line.Visible = 1;
    sTgt.Format.Line.ForeColor.RGB = rgb(0xd6, 0x27, 0x28);
    sTgt.Format.Line.Weight = 2;
    degradedFlags.push('wpsStaticOrHelperErrorBar');
  }

  ch.ChartGroups(2).Overlap = 100;
  ch.ChartGroups(2).GapWidth = 180;
  ch.Axes(XL_VALUE, XL_PRIMARY).MinimumScale = 0;
  ch.Axes(XL_VALUE, XL_PRIMARY).MaximumScale = plan.axisMax;
  ch.Axes(XL_VALUE, XL_SECONDARY).MinimumScale = 0;
  ch.Axes(XL_VALUE, XL_SECONDARY).MaximumScale = plan.axisMax;
  ch.Axes(XL_VALUE, XL_SECONDARY).TickLabelPosition = -4142;

  attachWpsChartMetadata(obj, {
    schemaVersion: 1,
    id: 'IC_POC8_BULLET',
    objectModel: 'Chart',
    chartType: 'bullet',
    sourceSheet: { name: sheetName },
    sourceRange: aux.address,
    auxMode: 'sameSheetRight',
    auxSheet: { name: sheetName },
    auxRange: aux.address,
    refreshMode: 'liveFormula',
    seriesRoles: res.seriesRoles,
    degradedFlags
  });
}

function buildWpsMekko(ws: any, sheetName: string): void {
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

  const aux = allocateAndWriteWpsAux(ws, 1, 14, matrix, 'mekko', '静态快照', 'IC_POC8_MEKKO');
  const obj = ws.ChartObjects().Add(20, 380, 360, 220);
  const ch = obj.Chart;
  ch.ChartType = XL_AREA_STACKED;
  ch.SetSourceData(
    ws.Range(ws.Cells.Item(aux.startRow, aux.startCol), ws.Cells.Item(aux.startRow + plan.matrixRows.length, aux.startCol + cols - 1)),
    XL_COLUMNS
  );
  ch.HasTitle = true;
  ch.ChartTitle.Text = 'PoC-8 #3 不等宽柱 Mekko（100 行最大余数法）';

  attachWpsChartMetadata(obj, {
    schemaVersion: 1,
    id: 'IC_POC8_MEKKO',
    objectModel: 'Chart',
    chartType: 'mekko',
    sourceSheet: { name: sheetName },
    sourceRange: aux.address,
    auxMode: 'sameSheetRight',
    auxSheet: { name: sheetName },
    auxRange: aux.address,
    refreshMode: 'staticSnapshot',
    seriesRoles: res.seriesRoles,
    degradedFlags: []
  });
}

function buildWpsRose(ws: any, sheetName: string): void {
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
  const cols = plan.sectors.length + 1;
  const matrix: unknown[][] = [
    ['', ...plan.sectors.map((s) => s.name)],
    ...plan.vertices.map((v) => [
      v.label,
      ...plan.sectors.map((_, sIdx) => (sIdx === v.sectorIndex ? v.radius : 0))
    ])
  ];

  const aux = allocateAndWriteWpsAux(ws, 1, 20, matrix, 'rose', '静态快照', 'IC_POC8_ROSE');
  const obj = ws.ChartObjects().Add(400, 380, 380, 240);
  const ch = obj.Chart;
  ch.ChartType = XL_RADAR_FILLED;
  // Explicit NewSeries() binding prevents SetSourceData from misinterpreting sparse leading empty labels as multi-row headers
  const labelRange = ws.Range(ws.Cells.Item(aux.startRow + 1, aux.startCol), ws.Cells.Item(aux.startRow + plan.vertices.length, aux.startCol));
  for (let s = 0; s < plan.sectors.length; s++) {
    const ser = ch.SeriesCollection().NewSeries();
    ser.Name = ws.Cells.Item(aux.startRow, aux.startCol + 1 + s);
    ser.XValues = labelRange;
    ser.Values = ws.Range(
      ws.Cells.Item(aux.startRow + 1, aux.startCol + 1 + s),
      ws.Cells.Item(aux.startRow + plan.vertices.length, aux.startCol + 1 + s)
    );
  }
  ch.HasTitle = true;
  ch.ChartTitle.Text = 'PoC-8 #4 南丁格尔玫瑰图（360 点填充雷达扇面，面积比例）';

  attachWpsChartMetadata(obj, {
    schemaVersion: 1,
    id: 'IC_POC8_ROSE',
    objectModel: 'Chart',
    chartType: 'rose',
    sourceSheet: { name: sheetName },
    sourceRange: aux.address,
    auxMode: 'sameSheetRight',
    auxSheet: { name: sheetName },
    auxRange: aux.address,
    refreshMode: 'staticSnapshot',
    seriesRoles: res.seriesRoles,
    degradedFlags: []
  });
}

function buildWpsPanelGroup(ws: any, sheetName: string): void {
  const xValues = [1, 2, 3, 4];
  const series = [
    { name: '华东', values: [10, 20, 30, 40] },
    { name: '华北', values: [5, 15, 25, 35] },
    { name: '华南', values: [12, 22, 18, 50] },
    { name: '西南', values: [8, 9, 11, 14] }
  ];
  const res = calculatePanelLayout(xValues, series, undefined, 185, 130, 10);
  const plan = res.value!;

  const matrix: unknown[][] = [
    ['季度', ...series.map((s) => s.name)],
    ...xValues.map((_, r) => [`Q${r + 1}`, ...series.map((s) => s.values[r])])
  ];
  const aux = allocateAndWriteWpsAux(ws, 1, 27, matrix, 'panel', '实时公式', plan.groupId);

  plan.subplots.forEach((sp, idx) => {
    const obj = ws.ChartObjects().Add(20 + sp.leftPt, 640 + sp.topPt, sp.widthPt, sp.heightPt);
    const ch = obj.Chart;
    ch.ChartType = XL_LINE;
    const s = ch.SeriesCollection().NewSeries();
    s.Name = sp.name;
    s.XValues = ws.Range(ws.Cells.Item(aux.startRow + 1, aux.startCol), ws.Cells.Item(aux.startRow + xValues.length, aux.startCol));
    s.Values = ws.Range(ws.Cells.Item(aux.startRow + 1, aux.startCol + 1 + idx), ws.Cells.Item(aux.startRow + xValues.length, aux.startCol + 1 + idx));
    ch.HasTitle = true;
    ch.ChartTitle.Text = `面板：${sp.name}`;
    ch.HasLegend = false;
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
      auxMode: 'sameSheetRight',
      auxSheet: { name: sheetName },
      auxRange: aux.address,
      refreshMode: 'liveFormula',
      seriesRoles: res.seriesRoles,
      degradedFlags: []
    });
  });
}

function buildWpsWaffle(wb: WpsWorkbookLike): string {
  // Spec §5.3 #11: Waffle defaults to _InkCraft_Data to prevent distorting user data row heights
  const dataSheet = getOrCreateWpsSheet(wb, '_InkCraft_Data');
  const res = calculateWaffle(0.125);
  const plan = res.value!;
  const aux = allocateAndWriteWpsAux(dataSheet, 1, 1, plan.grid, 'waffle', '静态快照', 'IC_POC8_WAFFLE', true);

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
  const fc = gridRange.FormatConditions.Add(1, 8, plan.highlightCount); // xlCellValue=1, xlLessEqual=8
  fc.Interior.Color = rgb(0x1f, 0x77, 0xb4);

  wb.Names.Add('_InkCraft_Range_IC_POC8_WAFFLE', gridRange);
  return `华夫饼 12.5% → ${plan.highlightCount} 格于 _InkCraft_Data`;
}
