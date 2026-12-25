import fs from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { DEFAULT_WPS_SETTINGS } from '../../src/InkCraft.Wps/src/config/wpsSettingsStore';
import { FORBIDDEN_USER_COPY } from '../../src/InkCraft.Wps/src/copy/terminologyRegistry';

const REPO_ROOT = path.resolve(__dirname, '..', '..');

describe('Task 2: WinUI 3 Fluent 2 Theme & Copy Cleanliness Guard (Excel WPF + WPS HTML)', () => {
  it('provides shared WinUI3Theme.xaml & winui3.css linked across all Excel WPF and WPS HTML views', () => {
    const xamlTheme = path.join(REPO_ROOT, 'src', 'InkCraft.Excel', 'UI', 'WinUI3Theme.xaml');
    const wpsCss = path.join(REPO_ROOT, 'src', 'InkCraft.Wps', 'src', 'ui', 'winui3.css');
    const aboutXaml = path.join(REPO_ROOT, 'src', 'InkCraft.Excel', 'Dialogs', 'AboutDialog.xaml');
    expect(fs.existsSync(xamlTheme), 'WinUI3Theme.xaml missing').toBe(true);
    expect(fs.existsSync(wpsCss), 'winui3.css missing').toBe(true);
    expect(fs.existsSync(aboutXaml), 'AboutDialog.xaml missing').toBe(true);

    const xamlViews = [
      'src/InkCraft.Excel/Dialogs/SettingsDialog.xaml',
      'src/InkCraft.Excel/Dialogs/TrendErrorDialog.xaml',
      'src/InkCraft.Excel/Dialogs/AboutDialog.xaml',
      'src/InkCraft.Excel/Dialogs/ChartWizardDialog.xaml',
      'src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml'
    ];
    for (const rel of xamlViews) {
      const content = fs.readFileSync(path.join(REPO_ROOT, rel), 'utf8');
      expect(content, `${rel} must merge WinUI3Theme.xaml`).toContain('WinUI3Theme.xaml');
      for (const bad of FORBIDDEN_USER_COPY) {
        expect(content, `Forbidden word "${bad}" found in ${rel}`).not.toContain(bad);
      }
    }

    const htmlViews = [
      'src/InkCraft.Wps/taskpane.html',
      'src/InkCraft.Wps/trend-error.html',
      'src/InkCraft.Wps/wizard.html'
    ];
    for (const rel of htmlViews) {
      const content = fs.readFileSync(path.join(REPO_ROOT, rel), 'utf8');
      expect(content, `${rel} must link winui3.css`).toContain('winui3.css');
      for (const bad of FORBIDDEN_USER_COPY) {
        expect(content, `Forbidden word "${bad}" found in ${rel}`).not.toContain(bad);
      }
    }
  });

  it('normalizes legacy theme IDs in WPS TaskPane, refreshes WPS Wizard profile after sample insert, and eliminates legacy Matplotlib colors in Excel TaskPane', () => {
    expect(DEFAULT_WPS_SETTINGS.defaultThemeId).toBe('fluent_modern');

    const taskpaneTs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/src/taskpane.ts'), 'utf8');
    expect(taskpaneTs).toContain('normalizeThemeId(');
    expect(taskpaneTs).not.toContain("'ink_blue_orange'");

    const wizardTs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/src/wizard.ts'), 'utf8');
    expect(wizardTs).not.toContain('div.innerHTML =');
    expect(wizardTs).toContain('profile = inspectWpsSelection()');

    const excelPaneCs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml.cs'), 'utf8');
    expect(excelPaneCs).not.toContain('"ink_blue_orange"');
    expect(excelPaneCs).not.toContain('0x1F, 0x77, 0xB4');
    expect(excelPaneCs).not.toContain('0xD6, 0x27, 0x28');
  });

  it('provides frameless Win11WindowChrome, WinUiTitleBar, and full WinUI 3 control templates (ComboBox, ToggleSwitch, SearchBox, SettingsCard, ScrollBar) across Excel & WPS', () => {
    const chromeCsPath = path.join(REPO_ROOT, 'src/InkCraft.Excel/UI/Win11WindowChrome.cs');
    const titleBarXamlPath = path.join(REPO_ROOT, 'src/InkCraft.Excel/UI/WinUiTitleBar.xaml');
    expect(fs.existsSync(chromeCsPath), 'Win11WindowChrome.cs missing').toBe(true);
    expect(fs.existsSync(titleBarXamlPath), 'WinUiTitleBar.xaml missing').toBe(true);

    const chromeCs = fs.readFileSync(chromeCsPath, 'utf8');
    expect(chromeCs).toContain('DwmSetWindowAttribute');
    expect(chromeCs).not.toContain('AllowsTransparency = true');

    const themeXaml = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Excel/UI/WinUI3Theme.xaml'), 'utf8');
    expect(themeXaml).toContain('TargetType="ComboBox"');
    expect(themeXaml).toContain('ControlTemplate TargetType="ComboBox"');
    expect(themeXaml).toContain('x:Key="WinUiToggleSwitch"');
    expect(themeXaml).toContain('x:Key="WinUiSearchBox"');
    expect(themeXaml).toContain('x:Key="WinUiSettingsCard"');
    expect(themeXaml).toContain('x:Key="WinUiSegmentedRadio"');
    expect(themeXaml).toContain('ControlTemplate TargetType="ScrollBar"');
    expect(themeXaml).toContain('ControlTemplate TargetType="CheckBox"');
    expect(themeXaml).toContain('ControlTemplate TargetType="RadioButton"');

    const css = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/src/ui/winui3.css'), 'utf8');
    expect(css).toContain('.winui-titlebar');
    expect(css).toContain('.winui-switch');
    expect(css).toContain('.winui-settings-card');
    expect(css).toContain('.winui-segmented');
    expect(css).toContain('.winui-choice-card');
  });
});
