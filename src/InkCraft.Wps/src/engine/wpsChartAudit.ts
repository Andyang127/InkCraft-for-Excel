import { ErrorCodes } from '../charts/types';
import { extractWpsMetadata, type WpsMetadataPayload } from '../poc2/wpsAuxWriter';
import { getDirectLabelMaxSeries, getLargeAxisThreshold, isPlaceholderTitle } from '../schemas/chartSchemaCatalog';
import { getTheme } from '../styling/themeRegistry';
import {
  GRIDLINE_COLOR,
  PRIMARY_ZH_FONT,
  applyWpsChartBaseStyle,
  restyleWpsChart,
  styleWpsAxis,
  styleWpsDataLabels
} from '../styling/wpsChartThemeStyler';
import { captureWpsChartState, restoreWpsChartState } from './wpsChartStatePreserver';

export interface ChartAuditItem {
  id: string;
  label: string;
  passed: boolean;
  detail: string;
}

export interface ChartAuditReport {
  items: ChartAuditItem[];
  passCount: number;
}

const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_PRIMARY = 1;
const DIRECT_LABEL_ELIGIBLE = new Set([4, 65, 51, 57]);
const AREA_TYPES = new Set([1, 76, 77]);
const PROTECTED_ROLES = new Set(['transparentSpacer', 'thresholdBand', 'referenceLine', 'labelHelper', 'outlier']);

export function auditWpsChart(chart: any): ChartAuditReport {
  const items: ChartAuditItem[] = [];

  // Rule 1: 结论前置标题
  let titleOk = false;
  let titleDetail = '缺少主标题或仍为默认占位文本，建议改为结论前置标题（绝不自动覆盖原内容）';
  try {
    const hasTitle = Boolean(chart.HasTitle);
    const text = hasTitle ? String(chart.ChartTitle?.Text ?? '') : '';
    const bold = hasTitle && Boolean(chart.ChartTitle?.Format?.TextFrame2?.TextRange?.Font?.Bold);
    const placeholder = isPlaceholderTitle(text);
    titleOk = hasTitle && bold && !placeholder;
    if (titleOk) titleDetail = '已配置加粗结论式标题';
    else if (hasTitle && placeholder) titleDetail = `当前标题「${text}」为默认占位符，建议改写为结论前置标题`;
    else if (hasTitle && !bold) titleDetail = '主标题未加粗，建议强化视觉层级';
  } catch {
    titleOk = false;
  }
  items.push({ id: 'rule_1_title_conclusion', label: '规则 1 · 结论前置标题', passed: titleOk, detail: titleDetail });

  // Rule 2: 最大化数据墨水比
  let plotOk = true;
  let gridOk = true;
  try { plotOk = Number(chart.PlotArea?.Format?.Line?.Visible ?? 0) === 0; } catch { plotOk = true; }
  try {
    const valAx = chart.Axes(XL_VALUE, XL_PRIMARY);
    if (valAx?.HasMajorGridlines) {
      const dash = Number(valAx.MajorGridlines?.Format?.Line?.DashStyle ?? 1);
      const rgb = Number(valAx.MajorGridlines?.Format?.Line?.ForeColor?.RGB ?? 0);
      gridOk = dash === 4 && rgb === GRIDLINE_COLOR;
    }
  } catch { gridOk = true; }
  const inkOk = plotOk && gridOk;
  items.push({
    id: 'rule_2_data_ink_denoise',
    label: '规则 2 · 数据墨水比去噪',
    passed: inkOk,
    detail: inkOk ? '绘图区无冗余外框且网格线已淡雅虚线弱化' : '存在多余绘图区边框或深色实线网格，建议执行样式提纯'
  });

  // Rule 3: 色彩克制与出版级字体规范
  let fontOk = false;
  let axisTickOk = true;
  try {
    const f = chart.ChartTitle?.Format?.TextFrame2?.TextRange?.Font;
    const name = String(f?.NameFarEast ?? f?.Name ?? '');
    fontOk = name.includes(PRIMARY_ZH_FONT) || name.includes('YaHei');
  } catch { fontOk = false; }
  try { axisTickOk = Number(chart.Axes(XL_CATEGORY, XL_PRIMARY)?.MajorTickMark ?? -4142) === -4142; } catch { axisTickOk = true; }
  const colorFontOk = fontOk && axisTickOk;
  items.push({
    id: 'rule_3_semantic_color',
    label: '规则 3 · 色彩与字体规范',
    passed: colorFontOk,
    detail: colorFontOk ? '已采用出版级无衬线字体与清爽坐标轴' : '字体或坐标轴刻度未统一规范，建议套用出版级主题'
  });

  // Rule 4: 直接标注优于图例
  let legendOk = true;
  let legendDetail = '图例布局合理';
  try {
    const hasLegend = Boolean(chart.HasLegend);
    const sCount = Number(chart.SeriesCollection().Count ?? 0);
    if (hasLegend) {
      legendOk = sCount > 1 && Number(chart.Legend?.Position ?? 0) === -4160;
      if (!legendOk) legendDetail = sCount <= 1 ? '单系列存在冗余图例，建议隐藏并直接标注' : '图例未置于顶部或可改用直接标注';
    }
  } catch { /* ignore */ }
  items.push({ id: 'rule_4_direct_label', label: '规则 4 · 直接标注优于图例', passed: legendOk, detail: legendDetail });

  // Rule 5: 数字格式化减负
  let scaleOk = true;
  let scaleDetail = '数值量级清晰易读';
  try {
    const valAx = chart.Axes(XL_VALUE, XL_PRIMARY);
    const maxVal = Number(valAx?.MaximumScale ?? 0);
    const fmt = String(valAx?.TickLabels?.NumberFormat ?? '');
    const hasScale = /"K"|"M"|万/i.test(fmt);
    if (Math.abs(maxVal) >= getLargeAxisThreshold() && !hasScale) {
      scaleOk = false;
      scaleDetail = `纵轴极大值达 ${maxVal.toLocaleString()}（≥ 10,000），建议点击「量级缩写」套用 K / M 或中文“万”缩放列`;
    }
  } catch { scaleOk = true; }
  items.push({ id: 'rule_5_number_scale', label: '规则 5 · 数字格式化减负', passed: scaleOk, detail: scaleDetail });

  // Rule 6: 跨端交付防变形 (frameless or subtle <=1pt Fluent card border ready for export)
  let exportReady = true;
  try {
    const vis = Number(chart.ChartArea?.Format?.Line?.Visible ?? 0);
    const w = Number(chart.ChartArea?.Format?.Line?.Weight ?? 0);
    exportReady = vis === 0 || (w > 0 && w <= 1.0);
  } catch { exportReady = true; }
  items.push({
    id: 'rule_6_export_delivery',
    label: '规则 6 · 跨端交付防变形',
    passed: exportReady,
    detail: exportReady ? '画布已去重框，可直接点击下方「导出高清图片」交付' : '外框线仍开启，建议先样式提纯再导出交付'
  });

  return { items, passCount: items.filter((i) => i.passed).length };
}

export function applyWpsDirectLabels(chartObject: any): { success: boolean; errorCode?: string; message: string } {
  const meta = extractWpsMetadata(String(chartObject?.ShapeRange?.AlternativeText ?? ''));
  if (meta?.objectModel === 'RangeVisual') {
    return { success: false, errorCode: ErrorCodes.UnsupportedObjectType, message: '区域微图（华夫饼）不支持直接标注。' };
  }
  const ch = chartObject?.Chart;
  const chartType = Number(ch?.ChartType ?? 0);
  if (AREA_TYPES.has(chartType) || !DIRECT_LABEL_ELIGIBLE.has(chartType)) {
    return {
      success: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: '面积图或当前复杂图类不做自动直接标注以防文字重叠，建议保留顶部精简图例。'
    };
  }

  const protectedSet = new Set<number>();
  for (const r of meta?.seriesRoles ?? []) {
    if (PROTECTED_ROLES.has(r.role)) protectedSet.add(r.index);
  }
  const totalSeries = Number(ch.SeriesCollection().Count ?? 0);
  const dataSeries: number[] = [];
  for (let i = 1; i <= totalSeries; i++) {
    if (!protectedSet.has(i)) dataSeries.push(i);
  }
  const maxAllowed = getDirectLabelMaxSeries();
  if (dataSeries.length === 0 || dataSeries.length > maxAllowed) {
    return {
      success: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: `当前非辅助系列数为 ${dataSeries.length}（超过规则 4 上限 ${maxAllowed}），为防标签拥挤遮挡，建议保持顶部图例。`
    };
  }

  const isLine = chartType === 4 || chartType === 65;
  for (const idx of dataSeries) {
    try {
      const ser = ch.SeriesCollection(idx);
      if (isLine) {
        ser.HasDataLabels = false;
        const ptCount = Number(ser.Points().Count ?? 0);
        if (ptCount > 0) {
          const lastPt = ser.Points(ptCount);
          lastPt.HasDataLabel = true;
          lastPt.DataLabel.ShowSeriesName = true;
          lastPt.DataLabel.ShowValue = true;
        }
      } else {
        styleWpsDataLabels(ser, { position: 2 });
      }
    } catch { /* ignore */ }
  }
  try { ch.HasLegend = false; } catch { /* ignore */ }
  return {
    success: true,
    message: isLine
      ? `已为 ${dataSeries.length} 条折线在末点挂载系列名与数值并隐藏冗余图例（支持撤销样式）。`
      : `已为 ${dataSeries.length} 组柱/条形系列开启直接数值标注并隐藏冗余图例（支持撤销样式）。`
  };
}

export function applyWpsOneClickPolish(
  chartObject: any,
  themeId = 'fluent_modern',
  existingMeta?: WpsMetadataPayload
): void {
  const resolvedMeta = existingMeta ?? extractWpsMetadata(String(chartObject?.ShapeRange?.AlternativeText ?? '')) ?? undefined;
  if (resolvedMeta?.objectModel === 'RangeVisual') return;

  const state = captureWpsChartState(chartObject);
  const ch = chartObject.Chart;
  const title = state.titleText || '数据分析图表';
  let sCount = 0;
  try { sCount = Number(ch.SeriesCollection().Count ?? 0); } catch { sCount = 0; }
  const showLegend = sCount > 1 && Boolean(ch.HasLegend);

  applyWpsChartBaseStyle(ch, title, 13.5, showLegend);
  styleWpsAxis(ch, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
  styleWpsAxis(ch, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false });

  if (resolvedMeta) {
    restyleWpsChart(chartObject, resolvedMeta, themeId);
  } else {
    const theme = getTheme(themeId);
    for (let i = 1; i <= sCount; i++) {
      try {
        const ser = ch.SeriesCollection(i);
        const color = theme.seriesRgb[(i - 1) % theme.seriesRgb.length];
        ser.Format.Fill.ForeColor.RGB = color;
        ser.Format.Line.ForeColor.RGB = color;
      } catch { /* ignore */ }
    }
  }

  restoreWpsChartState(chartObject, state);
}
