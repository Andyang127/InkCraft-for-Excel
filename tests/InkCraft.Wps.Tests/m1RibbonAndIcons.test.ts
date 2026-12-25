import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import ribbonConfig from '../../shared/rules/ribbon-config.json';
import { isRibbonControlVisible } from '../../src/InkCraft.Wps/src/ribbonVisibility';

const REPO_ROOT = path.resolve(__dirname, '..', '..');

describe('M2 Ribbon Activation, Brand .ico & 31-Icon WPS/Excel Pack', () => {
  it('activates M2 milestone showing 5 M2 groups and hiding M3 dynamic group', () => {
    expect(ribbonConfig.activeMilestone).toBe('M2');
    // Visible M2 groups & controls (5 groups: 原生增强, 统计图表, 衍生图表, 规范校验, 交付关于)
    for (const id of [
      'ic_grp_native',
      'ic_btn_zero_y',
      'ic_btn_bar_reverse',
      'ic_btn_trend_error',
      'ic_btn_secondary_color',
      'ic_grp_stats',
      'ic_btn_pareto',
      'ic_btn_spc',
      'ic_btn_histogram',
      'ic_btn_boxplot',
      'ic_grp_derived',
      'ic_btn_gantt',
      'ic_btn_dumbbell',
      'ic_btn_tornado',
      'ic_menu_more_derived',
      'ic_btn_quadrant',
      'ic_btn_lollipop',
      'ic_btn_slope',
      'ic_btn_step',
      'ic_btn_bullet',
      'ic_btn_gauge',
      'ic_btn_mekko',
      'ic_btn_waffle',
      'ic_btn_rose',
      'ic_btn_panel',
      'ic_grp_audit',
      'ic_btn_poc_pane',
      'ic_btn_denoise',
      'ic_btn_theme',
      'ic_btn_unit_scale',
      'ic_btn_restore_style',
      'ic_grp_delivery',
      'ic_btn_export',
      'ic_btn_wizard',
      'ic_btn_settings',
      'ic_btn_about'
    ]) {
      expect(isRibbonControlVisible(ribbonConfig, id), `${id} should be visible in M2`).toBe(true);
    }

    // Hidden M3 controls (no gray placeholders!) & removed stale PoC controls
    for (const id of [
      'ic_grp_dynamic',
      'ic_btn_bind_table',
      'ic_btn_dyn_name',
      'ic_btn_ctrl_link',
      'ic_btn_na_break',
      'ic_btn_audit_pane'
    ]) {
      expect(isRibbonControlVisible(ribbonConfig, id), `${id} should be hidden in M2`).toBe(false);
    }
  });

  it('ships valid multi-size inkcraft.ico and binds all >= 31 WPS M2 ribbon controls via getImage="GetImage" -> images/*.png', async () => {
    const icoPath = path.join(REPO_ROOT, 'shared', 'assets', 'inkcraft.ico');
    expect(fs.existsSync(icoPath), 'shared/assets/inkcraft.ico missing').toBe(true);
    const icoBytes = fs.readFileSync(icoPath);
    expect(icoBytes.length).toBeGreaterThan(200);
    expect(icoBytes[0]).toBe(0x00);
    expect(icoBytes[1]).toBe(0x00);
    expect(icoBytes[2]).toBe(0x01);
    expect(icoBytes[3]).toBe(0x00);

    const xml = fs.readFileSync(path.join(REPO_ROOT, 'src', 'InkCraft.Wps', 'ribbon.xml'), 'utf8');
    // WPS JSAPI requires dynamic getImage="GetImage" callback (static image="..." is ignored without loadImage)
    expect(xml).not.toMatch(/\simage="/);
    const getImageMatches = Array.from(xml.matchAll(/<(?:button|menu)\s+[^>]*id="([^"]+)"[^>]*getImage="GetImage"/g)).map(
      (m) => m[1]
    );
    expect(getImageMatches.length).toBeGreaterThanOrEqual(31);

    const { resolveWpsControlImage } = await import('../../src/InkCraft.Wps/src/ribbonIcons');
    for (const ctrlId of getImageMatches) {
      const rel = resolveWpsControlImage(ctrlId);
      expect(rel, `Control ${ctrlId} must resolve to images/<name>.png`).toMatch(/^images\/[a-z0-9_]+\.png$/);
      const iconName = path.basename(rel);
      const pngPath = path.join(REPO_ROOT, 'shared', 'assets', 'icons', iconName);
      expect(fs.existsSync(pngPath), `Missing icon PNG for ${ctrlId} -> ${rel}`).toBe(true);
      const pngBytes = fs.readFileSync(pngPath);
      expect(pngBytes[0]).toBe(0x89);
      expect(pngBytes[1]).toBe(0x50);
      expect(pngBytes[2]).toBe(0x4e);
      expect(pngBytes[3]).toBe(0x47);
    }
  });
});
