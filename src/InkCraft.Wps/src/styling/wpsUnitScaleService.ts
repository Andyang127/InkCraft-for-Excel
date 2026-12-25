import numberFormats from '../../../../shared/rules/number-formats.json';
import { ErrorCodes } from '../charts/types';
import { extractWpsMetadata } from '../poc2/wpsAuxWriter';

const XL_VALUE = 2;
const XL_PRIMARY = 1;
const PROTECTED_ROLES = new Set(['transparentSpacer', 'thresholdBand', 'referenceLine', 'labelHelper']);

export function applyWpsUnitScale(
  chartObj: any,
  unitKey: 'K' | 'M' | string
): { success: boolean; errorCode?: string; message: string } {
  const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
  if (meta?.objectModel === 'RangeVisual') {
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
      message: `单位「${unitKey}」不支持无损自定义格式（请选用 K 或 M）。`
    };
  }

  const ch = chartObj.Chart;
  try {
    ch.Axes(XL_VALUE, XL_PRIMARY).TickLabels.NumberFormat = rule.formatCode;
  } catch { /* ignore */ }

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

  return {
    success: true,
    message: `已无损应用单位减负格式「${unitKey}」（${rule.formatCode}），原单元格数值未修改。`
  };
}
