export interface WpsInkCraftSettings {
  schemaVersion: 1;
  defaultAuxMode: 'sameSheetRight' | 'dedicatedSheet';
  includeHiddenRows: boolean;
  defaultThemeId: string;
  defaultCanvasPreset: string;
  defaultExportDpi: 150 | 300 | 600;
  logLevel: 'Error' | 'Warn' | 'Info';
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
  defaultThemeId: 'ink_blue_orange',
  defaultCanvasPreset: 'standard_report',
  defaultExportDpi: 300,
  logLevel: 'Warn'
};

const LOCAL_STORAGE_KEY = 'inkcraft.settings.v1';

function normalizeSettings(raw: Partial<WpsInkCraftSettings> | null | undefined): WpsInkCraftSettings {
  return {
    schemaVersion: 1,
    defaultAuxMode: raw?.defaultAuxMode === 'dedicatedSheet' ? 'dedicatedSheet' : 'sameSheetRight',
    includeHiddenRows: Boolean(raw?.includeHiddenRows),
    defaultThemeId: raw?.defaultThemeId || 'ink_blue_orange',
    defaultCanvasPreset: raw?.defaultCanvasPreset || 'standard_report',
    defaultExportDpi: raw?.defaultExportDpi === 150 || raw?.defaultExportDpi === 600 ? raw.defaultExportDpi : 300,
    logLevel: raw?.logLevel === 'Error' || raw?.logLevel === 'Info' ? raw.logLevel : 'Warn'
  };
}

export function loadWpsSettings(
  ctx: WpsSettingsStoreContext = {}
): { settings: WpsInkCraftSettings; storageBackend: 'fileSystem' | 'localStorage' | 'default' } {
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
      // fall back to localStorage below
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
): { success: boolean; storageBackend: 'fileSystem' | 'localStorage' | 'none' } {
  const normalized = normalizeSettings(settings);
  const json = JSON.stringify(normalized, null, 2);
  const fs = ctx.fileSystem ?? (typeof window !== 'undefined' ? (window as any).wps?.FileSystem : undefined);
  const path = ctx.settingsPath ?? '';

  if (fs && path) {
    try {
      fs.WriteFile(path, json);
      return { success: true, storageBackend: 'fileSystem' };
    } catch {
      // fall back to localStorage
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
