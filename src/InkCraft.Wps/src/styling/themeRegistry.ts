import themesConfig from '../../../../shared/rules/themes.json';

export interface ThemeDefinition {
  id: string;
  name: string;
  accentHex: string[];
  accentRgb: number[];
  seriesHex: string[];
  seriesRgb: number[];
  mutedHex: string[];
  mutedRgb: number[];
  alertHex: string;
  alertRgb: number;
}

export function hexToBgr(hex: string): number {
  const clean = (hex || '').trim().replace(/^#/, '');
  if (clean.length !== 6) {
    throw new Error(`Invalid 6-digit hex color: ${hex}`);
  }
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return r | (g << 8) | (b << 16);
}

const CACHED_THEMES: ThemeDefinition[] = themesConfig.themes.map((t) => ({
  id: t.id,
  name: t.name,
  accentHex: [...t.accent],
  accentRgb: t.accent.map(hexToBgr),
  seriesHex: [...t.series],
  seriesRgb: t.series.map(hexToBgr),
  mutedHex: [...t.muted],
  mutedRgb: t.muted.map(hexToBgr),
  alertHex: t.alert,
  alertRgb: hexToBgr(t.alert)
}));

const THEME_ALIASES: Record<string, string> = {
  ink_blue_orange: 'fluent_modern',
  business_slate: 'editorial_slate'
};

export function normalizeThemeId(themeId?: string): string {
  if (!themeId) return CACHED_THEMES[0].id;
  const clean = themeId.trim().toLowerCase();
  return THEME_ALIASES[clean] ?? clean;
}

export function getThemes(): ThemeDefinition[] {
  return CACHED_THEMES;
}

export function getTheme(themeId?: string): ThemeDefinition {
  if (themeId) {
    const resolved = normalizeThemeId(themeId);
    const found = CACHED_THEMES.find((t) => t.id.toLowerCase() === resolved.toLowerCase());
    if (found) return found;
  }
  return CACHED_THEMES[0];
}
