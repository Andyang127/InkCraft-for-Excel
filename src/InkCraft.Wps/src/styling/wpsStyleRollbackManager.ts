import { ErrorCodes } from '../charts/types';
import { extractWpsMetadata, type WpsMetadataPayload } from '../poc2/wpsAuxWriter';
import {
  StyleSnapshotStore,
  buildSnapshotKey,
  type ChartStyleSnapshot,
  type SeriesStyleSnapshot
} from './styleSnapshotStore';

const XL_VALUE = 2;
const XL_PRIMARY = 1;
const PROTECTED_ROLES = new Set(['transparentSpacer', 'thresholdBand', 'referenceLine', 'labelHelper']);

export const globalWpsStyleSnapshotStore = new StyleSnapshotStore(20);

function getProtectedIndices(meta: WpsMetadataPayload | null): Set<number> {
  const set = new Set<number>();
  if (!meta) return set;
  for (const r of meta.seriesRoles ?? []) {
    if (PROTECTED_ROLES.has(r.role)) set.add(r.index);
  }
  return set;
}

export const captureAndRestoreWpsStyle = {
  buildKey(wb: any, sheet: any, chartObj: any): { key: string; meta: WpsMetadataPayload | null } {
    const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
    const wbId = String(wb?.FullName ?? wb?.Name ?? 'wb');
    const sheetId = String(sheet?.CodeName ?? sheet?.Name ?? 'sheet');
    const objId = meta?.groupId || meta?.id || String(chartObj?.Name ?? 'Chart');
    const kind = meta?.objectModel ?? 'Chart';
    return { key: buildSnapshotKey(wbId, sheetId, objId, kind), meta };
  },

  capture(store: StyleSnapshotStore, key: string, chartObj: any): void {
    const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
    if (meta?.objectModel === 'RangeVisual') return;
    const ch = chartObj.Chart;
    const snap: ChartStyleSnapshot = { seriesColors: [] };
    try { snap.chartAreaBorderVisible = Number(ch.ChartArea.Format.Line.Visible) !== 0; } catch { /* ignore */ }
    try { snap.hasLegend = Boolean(ch.HasLegend); } catch { /* ignore */ }
    try { snap.valueAxisNumberFormat = String(ch.Axes(XL_VALUE, XL_PRIMARY).TickLabels.NumberFormat ?? ''); } catch { /* ignore */ }

    const protectedSet = getProtectedIndices(meta);
    let count = 0;
    try { count = Number(ch.SeriesCollection().Count ?? 0); } catch { /* ignore */ }
    for (let i = 1; i <= count; i++) {
      if (protectedSet.has(i)) continue;
      const s = ch.SeriesCollection(i);
      const ss: SeriesStyleSnapshot = { index: i };
      try { ss.fillRgb = Number(s.Format.Fill.ForeColor.RGB); } catch { /* ignore */ }
      try { ss.lineRgb = Number(s.Format.Line.ForeColor.RGB); } catch { /* ignore */ }
      try {
        ss.hasDataLabels = Boolean(s.HasDataLabels);
        if (ss.hasDataLabels) {
          const dl = typeof s.DataLabels === 'function' ? s.DataLabels() : s.DataLabels;
          ss.dataLabelNumberFormat = String(dl?.NumberFormat ?? '');
        }
      } catch { /* ignore */ }
      snap.seriesColors.push(ss);
    }

    store.put(key, snap);
  },

  restore(store: StyleSnapshotStore, key: string, chartObj: any): { success: boolean; errorCode?: string; message: string } {
    const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
    if (meta?.objectModel === 'RangeVisual') {
      return { success: false, errorCode: ErrorCodes.UnsupportedObjectType, message: '区域微图（华夫饼）不支持样式回滚。' };
    }
    const snap = store.get(key);
    if (!snap) {
      return { success: false, errorCode: ErrorCodes.NoSupportedObjectSelected, message: '当前图表尚无可用的样式快照可供恢复。' };
    }

    const ch = chartObj.Chart;
    try { if (snap.chartAreaBorderVisible !== undefined) ch.ChartArea.Format.Line.Visible = snap.chartAreaBorderVisible ? 1 : 0; } catch { /* ignore */ }
    try { if (snap.hasLegend !== undefined) ch.HasLegend = snap.hasLegend; } catch { /* ignore */ }
    try {
      if (snap.valueAxisNumberFormat) {
        ch.Axes(XL_VALUE, XL_PRIMARY).TickLabels.NumberFormat = snap.valueAxisNumberFormat;
      }
    } catch { /* ignore */ }

    const protectedSet = getProtectedIndices(meta);
    let count = 0;
    try { count = Number(ch.SeriesCollection().Count ?? 0); } catch { /* ignore */ }
    for (const ss of snap.seriesColors) {
      if (ss.index < 1 || ss.index > count || protectedSet.has(ss.index)) continue;
      const s = ch.SeriesCollection(ss.index);
      try { if (ss.fillRgb !== undefined) s.Format.Fill.ForeColor.RGB = ss.fillRgb; } catch { /* ignore */ }
      try { if (ss.lineRgb !== undefined) s.Format.Line.ForeColor.RGB = ss.lineRgb; } catch { /* ignore */ }
      try {
        if (ss.hasDataLabels !== undefined) s.HasDataLabels = ss.hasDataLabels;
        if (ss.hasDataLabels && ss.dataLabelNumberFormat) {
          const dl = typeof s.DataLabels === 'function' ? s.DataLabels() : s.DataLabels;
          dl.NumberFormat = ss.dataLabelNumberFormat;
        }
      } catch { /* ignore */ }
    }

    return { success: true, message: '已恢复当前图表至修改前样式。' };
  }
};
