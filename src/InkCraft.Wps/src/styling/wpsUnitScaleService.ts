import numberFormats from '../../../../shared/rules/number-formats.json';
import { ErrorCodes } from '../charts/types';
import { allocateAndWriteWpsAux, attachWpsChartMetadata, extractWpsMetadata, getOrCreateWpsSheet } from '../poc2/wpsAuxWriter';
import { getTheme } from './themeRegistry';
import { applyWpsChartBaseStyle, styleWpsAxis, styleWpsDataLabels } from './wpsChartThemeStyler';

const XL_CATEGORY = 1;
const XL_VALUE = 2;
const XL_PRIMARY = 1;
const XL_COLUMN_CLUSTERED = 51;
const XL_COLUMNS = 2;
const PROTECTED_ROLES = new Set(['transparentSpacer', 'thresholdBand', 'referenceLine', 'labelHelper']);

export function applyWpsUnitScale(
  chartObj: any,
  unitKey: 'K' | 'M' | string
): { success: boolean; errorCode?: string; message: string } {
  return applyWpsUnitScaleToGroup([chartObj], unitKey);
}

export function applyWpsUnitScaleToGroup(
  targets: any[],
  unitKey: 'K' | 'M' | string
): { success: boolean; errorCode?: string; message: string } {
  if (!targets || targets.length === 0) {
    return { success: false, errorCode: ErrorCodes.NoSupportedObjectSelected, message: '请先选中嵌入式图表。' };
  }
  const firstMeta = extractWpsMetadata(String(targets[0]?.ShapeRange?.AlternativeText ?? ''));
  if (firstMeta?.objectModel === 'RangeVisual') {
    return {
      success: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: '区域微图（华夫饼）不支持数字单位减负。'
    };
  }

  const formats = numberFormats.formats as Record<string, { mode: string; formatCode: string | null }>;
  const rule = formats[unitKey];
  if (!rule || rule.mode !== 'customNumberFormat' || !rule.formatCode) {
    return {
      success: false,
      errorCode: ErrorCodes.UnsupportedObjectType,
      message: `单位「${unitKey}」不支持无损自定义格式（中文“万”请选用缩放辅助列复制新图）。`
    };
  }

  for (const chartObj of targets) {
    const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
    const ch = chartObj.Chart;
    try { ch.Axes(XL_VALUE, XL_PRIMARY).TickLabels.NumberFormat = rule.formatCode; } catch { /* ignore */ }

    const protectedSet = new Set<number>();
    for (const r of meta?.seriesRoles ?? []) {
      if (PROTECTED_ROLES.has(r.role)) protectedSet.add(r.index);
    }

    let count = 0;
    try { count = Number(ch.SeriesCollection().Count ?? 0); } catch { /* ignore */ }
    for (let i = 1; i <= count; i++) {
      if (protectedSet.has(i)) continue;
      try {
        const s = ch.SeriesCollection(i);
        if (s.HasDataLabels) {
          const dl = typeof s.DataLabels === 'function' ? s.DataLabels() : s.DataLabels;
          dl.NumberFormat = rule.formatCode;
        }
      } catch { /* ignore */ }
    }
  }

  return {
    success: true,
    message: targets.length > 1
      ? `已为整组图表（共 ${targets.length} 张）无损应用量级格式「${unitKey}」（${rule.formatCode}），原单元格数值未修改。`
      : `已无损应用单位减负格式「${unitKey}」（${rule.formatCode}），原单元格数值未修改。`
  };
}

export function createWpsWanScaledChartCopy(
  wb: any,
  sheet: any,
  chartObj: any,
  themeId = 'fluent_modern'
): { success: boolean; errorCode?: string; message: string } {
  const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
  if (meta?.objectModel === 'RangeVisual') {
    return { success: false, errorCode: ErrorCodes.UnsupportedObjectType, message: '区域微图（华夫饼）不支持中文“万”缩放复制。' };
  }
  try {
    const ch = chartObj.Chart;
    const sCount = Number(ch.SeriesCollection().Count ?? 0);
    if (sCount < 1) {
      return { success: false, errorCode: ErrorCodes.EmptyOrInvalidSelection, message: '当前图表无有效数据系列。' };
    }
    const s1 = ch.SeriesCollection(1);
    const xRaw = Array.isArray(s1.XValues) ? s1.XValues : [];
    const yRaw = Array.isArray(s1.Values) ? s1.Values : [];
    const n = Math.max(xRaw.length, yRaw.length);
    if (n < 1) {
      return { success: false, errorCode: ErrorCodes.EmptyOrInvalidSelection, message: '无法读取图表系列数值用于“万”单位缩放。' };
    }

    const id = `IC_WAN_${Date.now()}`;
    const auxSheet = getOrCreateWpsSheet(wb, '_InkCraft_Data');
    const matrix: unknown[][] = [['类别', `${String(s1.Name ?? '数值')}（万）`]];
    for (let r = 0; r < n; r++) {
      const num = Number(yRaw[r]);
      matrix.push([xRaw[r] ?? `项${r + 1}`, Number.isFinite(num) ? Math.round((num / 10000) * 10000) / 10000 : 0]);
    }
    const aux = allocateAndWriteWpsAux(auxSheet, 1, 1, matrix, 'wan_scaled', '缩放辅助列(/10000)', id, true);

    const left = Number(chartObj.Left ?? 20) + Number(chartObj.Width ?? 420) + 18;
    const top = Number(chartObj.Top ?? 20);
    const width = Number(chartObj.Width ?? 420);
    const height = Number(chartObj.Height ?? 280);
    const newCo = sheet.ChartObjects().Add(left, top, width, height);
    const newCh = newCo.Chart;
    newCh.ChartType = Number(ch.ChartType ?? XL_COLUMN_CLUSTERED) || XL_COLUMN_CLUSTERED;
    const dataRng = auxSheet.Range(
      auxSheet.Cells.Item(aux.startRow, aux.startCol),
      auxSheet.Cells.Item(aux.startRow + n, aux.startCol + 1)
    );
    newCh.SetSourceData(dataRng, XL_COLUMNS);
    const origTitle = ch.HasTitle ? String(ch.ChartTitle?.Text ?? '指标统计') : '指标统计';
    const titleWithUnit = origTitle.includes('万') ? origTitle : `${origTitle}（单位：万）`;
    applyWpsChartBaseStyle(newCh, titleWithUnit, 13.5, false);
    styleWpsAxis(newCh, XL_CATEGORY, XL_PRIMARY, { showMajorGridlines: false, showAxisLine: true });
    styleWpsAxis(newCh, XL_VALUE, XL_PRIMARY, { showMajorGridlines: true, showAxisLine: false, axisTitle: '单位：万' });
    try {
      const theme = getTheme(themeId);
      newCh.SeriesCollection(1).Format.Fill.ForeColor.RGB = theme.seriesRgb[0];
      newCh.Axes(XL_VALUE, XL_PRIMARY).TickLabels.NumberFormat = '0.0';
      styleWpsDataLabels(newCh.SeriesCollection(1), { position: 2 });
    } catch { /* ignore */ }

    attachWpsChartMetadata(newCo, {
      schemaVersion: 1,
      id,
      objectModel: 'Chart',
      chartType: 'wan_scaled',
      sourceSheet: { name: meta?.sourceSheet?.name ?? String(sheet.Name ?? 'Sheet1') },
      sourceRange: meta?.sourceRange ?? '',
      auxMode: 'dedicatedSheet',
      auxSheet: { name: aux.sheetName },
      auxRange: aux.address,
      refreshMode: 'staticSnapshot',
      seriesRoles: [{ index: 1, role: 'primary' }],
      degradedFlags: []
    });
    return {
      success: true,
      message: '已在 _InkCraft_Data 生成 /10000 缩放辅助列并复制新图（单位：万），原数据与原图表保持零修改。'
    };
  } catch (err) {
    return { success: false, errorCode: ErrorCodes.AuxWriteFailed, message: `生成“万”单位缩放副本失败：${err instanceof Error ? err.message : String(err)}` };
  }
}
