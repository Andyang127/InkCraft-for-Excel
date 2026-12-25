import { extractWpsMetadata, type WpsMetadataPayload } from '../poc2/wpsAuxWriter';
import { getTheme } from '../styling/themeRegistry';
import {
  GRIDLINE_COLOR,
  PRIMARY_ZH_FONT,
  applyWpsChartBaseStyle,
  restyleWpsChart,
  styleWpsAxis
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

export function auditWpsChart(chart: any): ChartAuditReport {
  const items: ChartAuditItem[] = [];

  let fontOk = false;
  try {
    const f = chart.ChartTitle?.Format?.TextFrame2?.TextRange?.Font;
    const name = String(f?.NameFarEast ?? f?.Name ?? '');
    fontOk = name.includes(PRIMARY_ZH_FONT);
  } catch {
    fontOk = false;
  }
  items.push({
    id: 'typography',
    label: '字体规范（微软雅黑）',
    passed: fontOk,
    detail: fontOk ? '已采用出版级中文字体' : '标题或全局未使用微软雅黑'
  });

  let titleOk = false;
  try {
    const bold = chart.ChartTitle?.Format?.TextFrame2?.TextRange?.Font?.Bold;
    titleOk = Boolean(chart.HasTitle) && Boolean(bold);
  } catch {
    titleOk = false;
  }
  items.push({
    id: 'title_hierarchy',
    label: '标题层级（加粗主标题）',
    passed: titleOk,
    detail: titleOk ? '标题层级清晰' : '缺少主标题或未加粗'
  });

  let plotOk = true;
  try {
    plotOk = Number(chart.PlotArea?.Format?.Line?.Visible ?? 0) === 0;
  } catch {
    plotOk = true;
  }
  items.push({
    id: 'plot_denoise',
    label: '绘图区去噪（无多余外框）',
    passed: plotOk,
    detail: plotOk ? '绘图区清爽无冗余框线' : '绘图区存在默认边框'
  });

  let gridOk = true;
  try {
    const valAx = chart.Axes(XL_VALUE, XL_PRIMARY);
    if (valAx?.HasMajorGridlines) {
      const dash = Number(valAx.MajorGridlines?.Format?.Line?.DashStyle ?? 1);
      const rgb = Number(valAx.MajorGridlines?.Format?.Line?.ForeColor?.RGB ?? 0);
      gridOk = dash === 4 && rgb === GRIDLINE_COLOR;
    }
  } catch {
    gridOk = true;
  }
  items.push({
    id: 'gridlines',
    label: '网格线弱化（浅灰虚线）',
    passed: gridOk,
    detail: gridOk ? '网格线已弱化处理' : '网格线仍为默认实线或过深'
  });

  let legendOk = true;
  try {
    const hasLegend = Boolean(chart.HasLegend);
    const sCount = Number(chart.SeriesCollection().Count ?? 0);
    if (hasLegend) {
      legendOk = sCount > 1 && Number(chart.Legend?.Position ?? 0) === -4160;
    }
  } catch {
    legendOk = true;
  }
  items.push({
    id: 'legend_hygiene',
    label: '图例精简（单系列隐藏/顶部居中）',
    passed: legendOk,
    detail: legendOk ? '图例布局合理' : '单系列存在冗余图例或未置顶'
  });

  let axisOk = true;
  try {
    axisOk = Number(chart.Axes(XL_CATEGORY, XL_PRIMARY)?.MajorTickMark ?? -4142) === -4142;
  } catch {
    axisOk = true;
  }
  items.push({
    id: 'axis_ticks',
    label: '坐标轴清爽（去除杂乱刻度线）',
    passed: axisOk,
    detail: axisOk ? '坐标轴样式清爽' : '坐标轴保留默认突出刻度短线'
  });

  return {
    items,
    passCount: items.filter((i) => i.passed).length
  };
}

export function applyWpsOneClickPolish(
  chartObject: any,
  themeId = 'ink_blue_orange',
  existingMeta?: WpsMetadataPayload
): void {
  // Critical #1: Always auto-extract metadata when omitted so transparentSpacer/referenceLine/outlier are strictly protected!
  const resolvedMeta = existingMeta ?? extractWpsMetadata(String(chartObject?.ShapeRange?.AlternativeText ?? '')) ?? undefined;
  if (resolvedMeta?.objectModel === 'RangeVisual') return;

  const state = captureWpsChartState(chartObject);
  const ch = chartObject.Chart;
  const title = state.titleText || '数据分析图表';
  let sCount = 0;
  try {
    sCount = Number(ch.SeriesCollection().Count ?? 0);
  } catch {
    sCount = 0;
  }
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
      } catch {
        // ignore
      }
    }
  }

  restoreWpsChartState(chartObject, state);
}
