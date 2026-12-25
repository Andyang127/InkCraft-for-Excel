export interface WpsInkCraftSettings {
  schemaVersion: 1;
  defaultAuxMode: 'sameSheetRight' | 'dedicatedSheet';
  includeHiddenRows: boolean;
  defaultThemeId: string;
  defaultCanvasPreset: string;
  defaultExportDpi: 150 | 300 | 600;
  logLevel: 'Error' | 'Warn' | 'Info';
  defaultFontFamily: string;
  autoApplyPolishOnCreate: boolean;
  showDataLabelsByDefault: boolean;
  hideDedicatedAuxSheet: boolean;
  styleRollbackCapacity: 5 | 10 | 20;
  defaultExportFormat: 'png' | 'emf';
  exportFileNameTemplate: string;
  successFeedbackMode: 'toast' | 'dialog';
  autoOpenTaskPaneOnCreate: boolean;
}

export interface WpsFileSystemLike {
  Exists(path: string): boolean;
  ReadFile(path: string): string;
  WriteFile(path: string, content: string): void;
}

export interface StorageLike {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
}

export interface WpsSettingsStoreContext {
  fileSystem?: WpsFileSystemLike | null;
  localStorage?: StorageLike | null;
  settingsPath?: string;
}

export const DEFAULT_WPS_SETTINGS: WpsInkCraftSettings = {
  schemaVersion: 1,
  defaultAuxMode: 'sameSheetRight',
  includeHiddenRows: false,
  defaultThemeId: 'fluent_modern',
  defaultCanvasPreset: 'standard_report',
  defaultExportDpi: 300,
  logLevel: 'Warn',
  defaultFontFamily: 'Microsoft YaHei UI',
  autoApplyPolishOnCreate: true,
  showDataLabelsByDefault: true,
  hideDedicatedAuxSheet: false,
  styleRollbackCapacity: 20,
  defaultExportFormat: 'png',
  exportFileNameTemplate: 'InkCraft_{ChartType}_{Date}',
  successFeedbackMode: 'toast',
  autoOpenTaskPaneOnCreate: false
};

const LOCAL_STORAGE_KEY = 'inkcraft.settings.v1';

export function formatWpsExportFileName(
  template: string | undefined,
  chartType: string | undefined,
  extension: 'png' | 'emf' = 'png',
  now: Date = new Date()
): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  const dateStr = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}`;
  const timeStr = `${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
  const tpl = (template || 'InkCraft_{ChartType}_{Date}').trim() || 'InkCraft_{ChartType}_{Date}';
  const ct = (chartType || 'Chart').trim() || 'Chart';
  const raw = tpl
    .replace(/\{ChartType\}/g, ct)
    .replace(/\{Date\}/g, dateStr)
    .replace(/\{Time\}/g, timeStr);
  const safeBase = raw.replace(/[\\/:*?"<>|]+/g, '_').replace(/^[_ ]+|[_ ]+$/g, '') || `InkCraft_${ct}_${dateStr}`;
  const ext = extension === 'emf' ? 'emf' : 'png';
  return `${safeBase}.${ext}`;
}

function normalizeSettings(raw: Partial<WpsInkCraftSettings> | null | undefined): WpsInkCraftSettings {
  const cap = raw?.styleRollbackCapacity;
  return {
    schemaVersion: 1,
    defaultAuxMode: raw?.defaultAuxMode === 'dedicatedSheet' ? 'dedicatedSheet' : 'sameSheetRight',
    includeHiddenRows: Boolean(raw?.includeHiddenRows),
    defaultThemeId: raw?.defaultThemeId || 'fluent_modern',
    defaultCanvasPreset: raw?.defaultCanvasPreset || 'standard_report',
    defaultExportDpi: raw?.defaultExportDpi === 150 || raw?.defaultExportDpi === 600 ? raw.defaultExportDpi : 300,
    logLevel: raw?.logLevel === 'Error' || raw?.logLevel === 'Info' ? raw.logLevel : 'Warn',
    defaultFontFamily: (raw?.defaultFontFamily || '').trim() || 'Microsoft YaHei UI',
    autoApplyPolishOnCreate: raw?.autoApplyPolishOnCreate !== false,
    showDataLabelsByDefault: raw?.showDataLabelsByDefault !== false,
    hideDedicatedAuxSheet: Boolean(raw?.hideDedicatedAuxSheet),
    styleRollbackCapacity: cap === 5 || cap === 10 || cap === 20 ? cap : 20,
    defaultExportFormat: raw?.defaultExportFormat === 'emf' ? 'emf' : 'png',
    exportFileNameTemplate: (raw?.exportFileNameTemplate || '').trim() || 'InkCraft_{ChartType}_{Date}',
    successFeedbackMode: raw?.successFeedbackMode === 'dialog' ? 'dialog' : 'toast',
    autoOpenTaskPaneOnCreate: Boolean(raw?.autoOpenTaskPaneOnCreate)
  };
}

export function loadWpsSettings(
  ctx: WpsSettingsStoreContext = {}
): { settings: WpsInkCraftSettings; storageBackend: 'fileSystem' | 'pluginStorage' | 'localStorage' | 'default' } {
  const fs = ctx.fileSystem ?? (typeof window !== 'undefined' ? (window as any).wps?.FileSystem : undefined);
  const path = ctx.settingsPath ?? '';
  if (fs && path) {
    try {
      if (fs.Exists(path)) {
        const text = fs.ReadFile(path);
        return { settings: normalizeSettings(JSON.parse(text)), storageBackend: 'fileSystem' };
      }
      return { settings: { ...DEFAULT_WPS_SETTINGS }, storageBackend: 'fileSystem' };
    } catch {
      // fall back to PluginStorage / localStorage below
    }
  }

  const ps = typeof window !== 'undefined' ? (window as any).wps?.PluginStorage : undefined;
  if (ps && typeof ps.getItem === 'function') {
    try {
      const text = ps.getItem(LOCAL_STORAGE_KEY);
      if (text && text.trim()) return { settings: normalizeSettings(JSON.parse(text)), storageBackend: 'pluginStorage' };
    } catch {
      // fall through
    }
  }

  const ls = ctx.localStorage ?? (typeof window !== 'undefined' ? window.localStorage : undefined);
  if (ls) {
    try {
      const text = ls.getItem(LOCAL_STORAGE_KEY);
      if (text) return { settings: normalizeSettings(JSON.parse(text)), storageBackend: 'localStorage' };
      return { settings: { ...DEFAULT_WPS_SETTINGS }, storageBackend: 'localStorage' };
    } catch {
      // ignore
    }
  }

  return { settings: { ...DEFAULT_WPS_SETTINGS }, storageBackend: 'default' };
}

export function saveWpsSettings(
  settings: WpsInkCraftSettings,
  ctx: WpsSettingsStoreContext = {}
): { success: boolean; storageBackend: 'fileSystem' | 'pluginStorage' | 'localStorage' | 'none' } {
  const normalized = normalizeSettings(settings);
  const json = JSON.stringify(normalized, null, 2);
  const fs = ctx.fileSystem ?? (typeof window !== 'undefined' ? (window as any).wps?.FileSystem : undefined);
  const path = ctx.settingsPath ?? '';

  if (fs && path) {
    try {
      fs.WriteFile(path, json);
      return { success: true, storageBackend: 'fileSystem' };
    } catch {
      // fall back to PluginStorage / localStorage
    }
  }

  const ps = typeof window !== 'undefined' ? (window as any).wps?.PluginStorage : undefined;
  if (ps && typeof ps.setItem === 'function') {
    try {
      ps.setItem(LOCAL_STORAGE_KEY, json);
      try {
        (ctx.localStorage ?? window.localStorage)?.setItem(LOCAL_STORAGE_KEY, json);
      } catch { /* ignore */ }
      return { success: true, storageBackend: 'pluginStorage' };
    } catch {
      // fall through
    }
  }

  const ls = ctx.localStorage ?? (typeof window !== 'undefined' ? window.localStorage : undefined);
  if (ls) {
    try {
      ls.setItem(LOCAL_STORAGE_KEY, json);
      return { success: true, storageBackend: 'localStorage' };
    } catch {
      // ignore
    }
  }

  return { success: false, storageBackend: 'none' };
}
