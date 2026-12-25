import { describe, expect, it } from 'vitest';
import {
  DEFAULT_WPS_SETTINGS,
  formatWpsExportFileName,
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

  it('migrates partial legacy JSON with safe defaults, clamps rollback capacity, and formats export filenames', () => {
    const mem = new Map<string, string>();
    mem.set('inkcraft.settings.v1', JSON.stringify({ defaultThemeId: 'ink_blue_orange', styleRollbackCapacity: -3 }));
    const lsMock = {
      getItem: (k: string) => mem.get(k) ?? null,
      setItem: (k: string, v: string) => mem.set(k, v)
    };
    const loaded = loadWpsSettings({ localStorage: lsMock });
    expect(loaded.settings.defaultFontFamily).toBe('Microsoft YaHei UI');
    expect(loaded.settings.autoApplyPolishOnCreate).toBe(true);
    expect(loaded.settings.showDataLabelsByDefault).toBe(true);
    expect(loaded.settings.hideDedicatedAuxSheet).toBe(false);
    expect(loaded.settings.styleRollbackCapacity).toBe(20);
    expect(loaded.settings.defaultExportFormat).toBe('png');
    expect(loaded.settings.successFeedbackMode).toBe('toast');
    expect(formatWpsExportFileName('InkCraft_{ChartType}_{Date}', 'pareto', 'png', new Date(2026, 11, 25))).toBe('InkCraft_pareto_20261225.png');
  });
});
