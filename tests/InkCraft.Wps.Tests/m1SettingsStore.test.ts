import { describe, expect, it } from 'vitest';
import {
  DEFAULT_WPS_SETTINGS,
  loadWpsSettings,
  saveWpsSettings
} from '../../src/InkCraft.Wps/src/config/wpsSettingsStore';

describe('M1 WPS Settings Store (FileSystem + localStorage fallback)', () => {
  it('prefers wps.FileSystem when available and shares JSON schema', () => {
    const files = new Map<string, string>();
    const fsMock = {
      Exists: (p: string) => files.has(p),
      ReadFile: (p: string) => files.get(p) ?? '',
      WriteFile: (p: string, content: string) => files.set(p, content)
    };

    const resSave = saveWpsSettings(
      { ...DEFAULT_WPS_SETTINGS, defaultThemeId: 'business_slate', defaultExportDpi: 600 },
      { fileSystem: fsMock, settingsPath: 'C:\\mock\\settings.json' }
    );
    expect(resSave.storageBackend).toBe('fileSystem');

    const loaded = loadWpsSettings({ fileSystem: fsMock, settingsPath: 'C:\\mock\\settings.json' });
    expect(loaded.storageBackend).toBe('fileSystem');
    expect(loaded.settings.defaultThemeId).toBe('business_slate');
    expect(loaded.settings.defaultExportDpi).toBe(600);
  });

  it('falls back cleanly to localStorage and marks SettingsStore: localStorage when FileSystem throws', () => {
    const mem = new Map<string, string>();
    const lsMock = {
      getItem: (k: string) => mem.get(k) ?? null,
      setItem: (k: string, v: string) => mem.set(k, v)
    };
    const brokenFs = {
      Exists: () => { throw new Error('sandbox denied'); },
      ReadFile: () => { throw new Error('sandbox denied'); },
      WriteFile: () => { throw new Error('sandbox denied'); }
    };

    const saved = saveWpsSettings(
      { ...DEFAULT_WPS_SETTINGS, defaultAuxMode: 'dedicatedSheet' },
      { fileSystem: brokenFs, localStorage: lsMock, settingsPath: 'C:\\mock\\settings.json' }
    );
    expect(saved.storageBackend).toBe('localStorage');

    const loaded = loadWpsSettings({ fileSystem: brokenFs, localStorage: lsMock, settingsPath: 'C:\\mock\\settings.json' });
    expect(loaded.storageBackend).toBe('localStorage');
    expect(loaded.settings.defaultAuxMode).toBe('dedicatedSheet');
  });
});
