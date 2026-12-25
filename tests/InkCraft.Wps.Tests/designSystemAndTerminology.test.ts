import { describe, expect, it } from 'vitest';
import { designTokens } from '../../src/InkCraft.Wps/src/design/designTokens';
import {
  FORBIDDEN_USER_COPY,
  getAllChartTerms,
  getChartTerm,
  getControlLabel,
  getGroupLabel
} from '../../src/InkCraft.Wps/src/copy/terminologyRegistry';
import { getTheme } from '../../src/InkCraft.Wps/src/styling/themeRegistry';

describe('Task 1: Single Source of Truth (Light Fluent Design Tokens & Professional Terminology)', () => {
  it('loads lighter WinUI 3 Fluent palette and transparently aliases legacy theme IDs', () => {
    expect(designTokens.defaultThemeId).toBe('fluent_modern');
    expect(designTokens.chartPalette.primaryHex).toBe('#2B88D8');
    expect(designTokens.chartPalette.secondaryHex).toBe('#E5874F');
    expect(designTokens.chartPalette.tertiaryHex).toBe('#3AA886');
    expect(designTokens.ui.canvasBackgroundHex).toBe('#F5F7FA');

    const legacyDefault = getTheme('ink_blue_orange');
    expect(legacyDefault.id).toBe('fluent_modern');
    expect(legacyDefault.seriesHex[0]).toBe('#2B88D8');

    const legacySlate = getTheme('business_slate');
    expect(legacySlate.id).toBe('editorial_slate');
  });

  it('covers all 17 charts with sample tables and zero forbidden words', () => {
    const all = getAllChartTerms();
    expect(all.length).toBeGreaterThanOrEqual(17);

    const required17 = [
      'pareto', 'spc', 'histogram', 'boxplot',
      'gantt', 'dumbbell', 'tornado', 'quadrant', 'lollipop',
      'slope', 'step', 'bullet', 'gauge', 'mekko', 'waffle', 'rose', 'panel'
    ];
    for (const key of required17) {
      const term = getChartTerm(key);
      expect(term, `missing term for ${key}`).toBeDefined();
      expect(term!.sampleTable.length).toBeGreaterThanOrEqual(2);
      const blob = `${term!.canonicalName} ${term!.aliases.join(' ')} ${term!.summary} ${term!.requiredColumns}`;
      for (const bad of FORBIDDEN_USER_COPY) {
        expect(blob, `forbidden word "${bad}" in ${key}`).not.toContain(bad);
      }
    }

    expect(getGroupLabel('ic_grp_delivery')).toBe('交付与关于');
    expect(getControlLabel('ic_btn_denoise')).toBe('样式提纯');
    expect(getControlLabel('ic_btn_unit_scale')).toBe('量级缩写');
    expect(getControlLabel('ic_btn_restore_style')).toBe('撤销样式');
    expect(getControlLabel('ic_btn_poc_pane')).toBe('墨语工作台');
    expect(getControlLabel('ic_btn_zero_y')).toBe('纵轴归零');
  });
});
