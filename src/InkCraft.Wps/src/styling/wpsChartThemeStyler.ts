import { designTokens } from '../design/designTokens';
import { getCanvasPreset } from '../layout/canvasLayoutEngine';
import { rgb, type WpsMetadataPayload } from '../poc2/wpsAuxWriter';
import { getTheme, hexToBgr } from './themeRegistry';

export const PRIMARY_ZH_FONT = designTokens.chartChrome.fontZh;
export const DEFAULT_WIDTH_PT = designTokens.chartChrome.canvasWidthPt;
export const DEFAULT_HEIGHT_PT = designTokens.chartChrome.canvasHeightPt;

let fontFamilyOverride: string | null = null;
let autoPolishOnCreate = true;
let showDataLabelsByDefault = true;

export interface WpsRenderPreferences {
  fontFamily?: string | null;
  autoPolish?: boolean;
  showDataLabels?: boolean;
}

export function applyWpsRenderPreferences(prefs: WpsRenderPreferences): void {
  if (prefs.fontFamily !== undefined) {
    const trimmed = prefs.fontFamily ? prefs.fontFamily.trim() : '';
    fontFamilyOverride = trimmed || null;
  }
  if (prefs.autoPolish !== undefined) {
    autoPolishOnCreate = Boolean(prefs.autoPolish);
  }
  if (prefs.showDataLabels !== undefined) {
    showDataLabelsByDefault = Boolean(prefs.showDataLabels);
  }
}

export function getPrimaryZhFont(): string {
  return fontFamilyOverride ?? PRIMARY_ZH_FONT;
}

export function shouldShowWpsDataLabels(): boolean {
  return showDataLabelsByDefault;
}

export const INK_BLUE_ORANGE_SERIES = getTheme(designTokens.defaultThemeId).seriesRgb;

export const TITLE_COLOR = designTokens.chartChromeBgr.title;
export const SUBTITLE_COLOR = designTokens.chartChromeBgr.subtitle;
export const AXIS_TEXT_COLOR = designTokens.chartChromeBgr.axisText;
export const GRIDLINE_COLOR = designTokens.chartChromeBgr.gridline;
export const AXIS_LINE_COLOR = designTokens.chartChromeBgr.axisLine;
export const CARD_BORDER_COLOR = designTokens.chartChromeBgr.cardBorder;
export const ALERT_COLOR = designTokens.chartPaletteBgr.alert;
export const MUTED_DARK = hexToBgr(designTokens.chartPalette.neutralSeriesHex);

const XL_LEGEND_POSITION_TOP = -4160;
const MSO_LINE_DASH = 4;

export function applyWpsChartBaseStyle(
  chart: any,
  title: string,
  titleSizePt = designTokens.chartChrome.titlePt,
  showLegend = false
): void {
  const fontZh = getPrimaryZhFont();
  if (autoPolishOnCreate) {
    try {
      chart.ChartArea.Format.Fill.ForeColor.RGB = rgb(0xff, 0xff, 0xff);
      chart.ChartArea.Format.Line.Visible = 1;
      chart.ChartArea.Format.Line.ForeColor.RGB = CARD_BORDER_COLOR;
      chart.ChartArea.Format.Line.Weight = designTokens.chartChrome.cardBorderWeightPt;
    } catch {
      // ignore on minimal hosts/mocks
    }

    try {
      chart.PlotArea.Format.Fill.Visible = 0;
      chart.PlotArea.Format.Line.Visible = 0;
    } catch {
      // ignore
    }
  }

  try {
    const f = chart.ChartArea.Format.TextFrame2.TextRange.Font;
    f.NameFarEast = fontZh;
    f.Name = fontZh;
    f.Size = 9;
    f.Fill.ForeColor.RGB = AXIS_TEXT_COLOR;
  } catch {
    // ignore
  }

  chart.HasTitle = true;
  chart.ChartTitle.Text = title;
  try {
    const tf = chart.ChartTitle.Format.TextFrame2.TextRange.Font;
    tf.NameFarEast = fontZh;
    tf.Name = fontZh;
    tf.Size = titleSizePt;
    tf.Bold = -1;
    tf.Fill.ForeColor.RGB = TITLE_COLOR;
  } catch {
    try {
      chart.ChartTitle.Font.Name = fontZh;
      chart.ChartTitle.Font.Size = titleSizePt;
      chart.ChartTitle.Font.Bold = true;
      chart.ChartTitle.Font.Color = TITLE_COLOR;
    } catch {
      // ignore
    }
  }

  chart.HasLegend = showLegend;
  if (showLegend) {
    try {
      chart.Legend.Position = XL_LEGEND_POSITION_TOP;
      chart.Legend.Format.Line.Visible = 0;
      chart.Legend.Format.Fill.Visible = 0;
      const lf = chart.Legend.Format.TextFrame2.TextRange.Font;
      lf.NameFarEast = fontZh;
      lf.Name = fontZh;
      lf.Size = 9;
      lf.Fill.ForeColor.RGB = AXIS_TEXT_COLOR;
    } catch {
      // ignore
    }
  }
}

export function styleWpsAxis(
  chart: any,
  axisType: number,
  axisGroup = 1,
  options: {
    showMajorGridlines?: boolean;
    showAxisLine?: boolean;
    axisTitle?: string;
    numberFormat?: string;
  } = {}
): void {
  const fontZh = getPrimaryZhFont();
  try {
    const axis = chart.Axes(axisType, axisGroup);
    if (autoPolishOnCreate) {
      axis.MajorTickMark = -4142;
      axis.MinorTickMark = -4142;
    }

    try {
      axis.TickLabels.Font.Name = fontZh;
      axis.TickLabels.Font.Size = 9;
      axis.TickLabels.Font.Color = AXIS_TEXT_COLOR;
    } catch {
      // ignore
    }

    if (options.numberFormat) {
      axis.TickLabels.NumberFormat = options.numberFormat;
    }

    if (autoPolishOnCreate) {
      if (options.showAxisLine !== false) {
        try {
          axis.Format.Line.Visible = 1;
          axis.Format.Line.ForeColor.RGB = AXIS_LINE_COLOR;
          axis.Format.Line.Weight = 0.75;
        } catch {
          // ignore
        }
      } else {
        try {
          axis.Format.Line.Visible = 0;
        } catch {
          // ignore
        }
      }

      const showGrid = options.showMajorGridlines === true;
      axis.HasMajorGridlines = showGrid;
      if (showGrid) {
        try {
          axis.MajorGridlines.Format.Line.Visible = 1;
          axis.MajorGridlines.Format.Line.ForeColor.RGB = GRIDLINE_COLOR;
          axis.MajorGridlines.Format.Line.Weight = designTokens.chartChrome.gridlineWeightPt;
          axis.MajorGridlines.Format.Line.DashStyle = MSO_LINE_DASH;
        } catch {
          // ignore
        }
      }
    }

    if (options.axisTitle) {
      try {
        axis.HasTitle = true;
        axis.AxisTitle.Text = options.axisTitle;
        const atf = axis.AxisTitle.Format.TextFrame2.TextRange.Font;
        atf.NameFarEast = fontZh;
        atf.Name = fontZh;
        atf.Size = 9;
        atf.Fill.ForeColor.RGB = SUBTITLE_COLOR;
      } catch {
        // ignore
      }
    }
  } catch {
    // ignore for axis-less chart types
  }
}

export function styleWpsDataLabels(
  series: any,
  options: { numberFormat?: string; position?: number; textColor?: number } = {}
): void {
  try {
    if (!showDataLabelsByDefault) {
      series.HasDataLabels = false;
      return;
    }
    const fontZh = getPrimaryZhFont();
    series.HasDataLabels = true;
    const dl = typeof series.DataLabels === 'function' ? series.DataLabels() : series.DataLabels;
    if (options.position !== undefined) dl.Position = options.position;
    if (options.numberFormat) dl.NumberFormat = options.numberFormat;
    const f = dl.Format.TextFrame2.TextRange.Font;
    f.NameFarEast = fontZh;
    f.Name = fontZh;
    f.Size = 9;
    f.Fill.ForeColor.RGB = options.textColor ?? AXIS_TEXT_COLOR;
  } catch {
    // ignore
  }
}

export function restyleWpsChart(
  chartObject: any,
  meta: WpsMetadataPayload,
  themeId: string,
  canvasPresetId?: string
): void {
  const theme = getTheme(themeId);
  const ch = chartObject.Chart;

  if (canvasPresetId) {
    const preset = getCanvasPreset(canvasPresetId);
    try {
      chartObject.Width = preset.widthPt;
      chartObject.Height = preset.heightPt;
    } catch {
      // ignore
    }
  }

  let existingTitle = '';
  try {
    if (ch.HasTitle) {
      existingTitle = String(ch.ChartTitle?.Text ?? '');
    }
  } catch {
    // ignore
  }

  if (existingTitle) {
    applyWpsChartBaseStyle(ch, existingTitle, designTokens.chartChrome.titlePt, Boolean(ch.HasLegend));
  }

  let seriesCount = 0;
  try {
    seriesCount = Number(ch.SeriesCollection().Count ?? 0);
  } catch {
    // ignore
  }

  let primaryIdx = 0;
  for (const roleEntry of meta.seriesRoles ?? []) {
    if (roleEntry.index < 1 || roleEntry.index > seriesCount) continue;
    const ser = ch.SeriesCollection(roleEntry.index);

    switch (roleEntry.role) {
      case 'transparentSpacer':
        try {
          ser.Format.Fill.Visible = 0;
          ser.Format.Line.Visible = 0;
        } catch {
          // ignore
        }
        break;

      case 'thresholdBand':
      case 'referenceLine':
        break;

      case 'labelHelper':
        try {
          ser.MarkerStyle = -4142;
        } catch {
          // ignore
        }
        break;

      case 'primary': {
        const ct = meta.chartType.toLowerCase();
        if (ct === 'gauge') {
          // Gauge pointer pie series: color ONLY needle slice Points(2) and keep Points(1) & Points(3) invisible
          try {
            ser.Points(1).Format.Fill.Visible = 0;
            ser.Points(1).Format.Line.Visible = 0;
            ser.Points(2).Format.Fill.ForeColor.RGB = designTokens.semanticBgr.gaugeNeedle;
            ser.Points(2).Format.Line.Visible = 0;
            ser.Points(3).Format.Fill.Visible = 0;
            ser.Points(3).Format.Line.Visible = 0;
          } catch {
            // ignore
          }
          break;
        }
        if (ct === 'dumbbell') {
          try {
            ser.MarkerForegroundColor = theme.seriesRgb[0];
            ser.MarkerBackgroundColor = 0xffffff;
          } catch {
            // ignore
          }
          break;
        }
        if (ct === 'boxplot') {
          applyWpsSeriesColor(ser, theme.seriesRgb[0], false);
          break;
        }
        const color = theme.seriesRgb[primaryIdx % theme.seriesRgb.length];
        primaryIdx++;
        applyWpsSeriesColor(ser, color, false);
        break;
      }

      case 'accent': {
        const color = theme.accentRgb.length > 1 ? theme.accentRgb[1] : theme.seriesRgb[0];
        applyWpsSeriesColor(ser, color, false);
        break;
      }

      case 'outlier':
        applyWpsSeriesColor(ser, theme.alertRgb, true);
        break;
    }
  }
}

function applyWpsSeriesColor(ser: any, bgrColor: number, markerOnly: boolean): void {
  try {
    if (!markerOnly) {
      ser.Format.Fill.ForeColor.RGB = bgrColor;
      ser.Format.Line.ForeColor.RGB = bgrColor;
    }
    ser.MarkerForegroundColor = bgrColor;
    ser.MarkerBackgroundColor = bgrColor;
  } catch {
    // ignore
  }
}
