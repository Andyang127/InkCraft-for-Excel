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
const PROTECTED_ROLES = new Set(['transparentSpacer', 'thresholdBand', 'referenceLine', 'labelHelper', 'outlier']);

export const globalWpsStyleSnapshotStore = new StyleSnapshotStore(20);

function getProtectedIndices(meta: WpsMetadataPayload | null): Set<number> {
  const set = new Set<number>();
  if (!meta) return set;
  for (const r of meta.seriesRoles ?? []) {
    if (PROTECTED_ROLES.has(r.role)) set.add(r.index);
  }
  return set;
}

function findGroupMembers(sheet: any, groupId: string): any[] {
  const members: any[] = [];
  if (!sheet || !groupId) return members;
  try {
    const count = Number(sheet.ChartObjects?.()?.Count ?? 0);
    for (let i = 1; i <= count; i++) {
      const co = sheet.ChartObjects(i);
      const m = extractWpsMetadata(String(co?.ShapeRange?.AlternativeText ?? ''));
      if (m?.groupId && m.groupId.toLowerCase() === groupId.toLowerCase()) {
        members.push(co);
      }
    }
  } catch { /* ignore */ }
  return members;
}

function captureSingle(chartObj: any, meta: WpsMetadataPayload | null): ChartStyleSnapshot {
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
  return snap;
}

function restoreSingle(chartObj: any, meta: WpsMetadataPayload | null, snap: ChartStyleSnapshot): void {
  const ch = chartObj.Chart;
  try { if (snap.chartAreaBorderVisible !== undefined) ch.ChartArea.Format.Line.Visible = snap.chartAreaBorderVisible ? -1 : 0; } catch { /* ignore */ }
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
}

export const captureAndRestoreWpsStyle = {
  buildKey(wb: any, sheet: any, chartObj: any): { key: string; meta: WpsMetadataPayload | null } {
    const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
    const wbId = String(wb?.FullName || wb?.Name || 'wb').trim() || 'wb';
    const sheetId = String(sheet?.CodeName || sheet?.Name || 'sheet').trim() || 'sheet';
    const objId = meta?.groupId || meta?.id || String(chartObj?.Name || 'Chart');
    const kind = meta?.objectModel ?? 'Chart';
    return { key: buildSnapshotKey(wbId, sheetId, objId, kind), meta };
  },

  capture(store: StyleSnapshotStore, key: string, chartObj: any, sheet?: any): void {
    const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
    if (meta?.objectModel === 'RangeVisual') return;
    if (meta?.groupId && sheet) {
      const members = findGroupMembers(sheet, meta.groupId);
      if (members.length > 0) {
        const groupMembers: Record<string, ChartStyleSnapshot> = {};
        for (const m of members) {
          const mMeta = extractWpsMetadata(String(m?.ShapeRange?.AlternativeText ?? ''));
          const mKey = mMeta?.id || String(m?.Name || 'Chart');
          groupMembers[mKey] = captureSingle(m, mMeta);
        }
        store.put(key, { seriesColors: [], groupMembers });
        return;
      }
    }
    store.put(key, captureSingle(chartObj, meta));
  },

  restore(
    store: StyleSnapshotStore,
    key: string,
    chartObj: any,
    sheet?: any
  ): { success: boolean; errorCode?: string; message: string } {
    const meta = extractWpsMetadata(String(chartObj?.ShapeRange?.AlternativeText ?? ''));
    if (meta?.objectModel === 'RangeVisual') {
      return { success: false, errorCode: ErrorCodes.UnsupportedObjectType, message: '区域微图（华夫饼）不支持样式回滚。' };
    }
    const snap = store.get(key);
    if (!snap) {
      return { success: false, errorCode: ErrorCodes.NoSupportedObjectSelected, message: '当前图表尚无可用的样式快照可供恢复。' };
    }

    if (meta?.groupId && sheet && snap.groupMembers) {
      const members = findGroupMembers(sheet, meta.groupId);
      let restored = 0;
      for (const m of members) {
        const mMeta = extractWpsMetadata(String(m?.ShapeRange?.AlternativeText ?? ''));
        const mKey = mMeta?.id || String(m?.Name || 'Chart');
        const mSnap = snap.groupMembers[mKey];
        if (mSnap) {
          restoreSingle(m, mMeta, mSnap);
          restored++;
        }
      }
      if (restored > 0) {
        return { success: true, message: `已恢复整组图表（${restored} 张）至修改前样式。` };
      }
    }

    restoreSingle(chartObj, meta, snap);
    return { success: true, message: '已恢复当前图表至修改前样式。' };
  }
};
