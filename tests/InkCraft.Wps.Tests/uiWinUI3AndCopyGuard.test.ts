import fs from 'node:fs';
import path from 'node:path';
import vm from 'node:vm';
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

  it('enforces ZERO legacy MessageBox.Show in Excel C# and ZERO alert/confirm/prompt in WPS TypeScript', () => {
    const walk = (dir: string, ext: string): string[] => {
      const out: string[] = [];
      for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
        if (entry.name === 'bin' || entry.name === 'obj' || entry.name === 'dist' || entry.name === 'node_modules') continue;
        const full = path.join(dir, entry.name);
        if (entry.isDirectory()) out.push(...walk(full, ext));
        else if (entry.name.endsWith(ext)) out.push(full);
      }
      return out;
    };

    const excelCsFiles = walk(path.join(REPO_ROOT, 'src', 'InkCraft.Excel'), '.cs');
    for (const file of excelCsFiles) {
      const content = fs.readFileSync(file, 'utf8');
      expect(content, `Legacy MessageBox.Show found in ${path.relative(REPO_ROOT, file)}`).not.toMatch(/\bMessageBox\.Show\s*\(/);
    }

    const wpsTsFiles = walk(path.join(REPO_ROOT, 'src', 'InkCraft.Wps', 'src'), '.ts');
    for (const file of wpsTsFiles) {
      const content = fs.readFileSync(file, 'utf8');
      expect(content, `Legacy alert/confirm/prompt found in ${path.relative(REPO_ROOT, file)}`).not.toMatch(/(?<!\.)\b(alert|confirm|prompt)\s*\(/);
    }

    // All WPS standalone dialog HTML pages must link winui3.css & contain zero forbidden words
    const extraWpsPages = [
      'src/InkCraft.Wps/settings.html',
      'src/InkCraft.Wps/about.html',
      'src/InkCraft.Wps/choice-dialog.html',
      'src/InkCraft.Wps/export-dialog.html',
      'src/InkCraft.Wps/chart-params.html'
    ];
    for (const rel of extraWpsPages) {
      const full = path.join(REPO_ROOT, rel);
      expect(fs.existsSync(full), `Missing WPS WinUI 3 dialog ${rel}`).toBe(true);
      const html = fs.readFileSync(full, 'utf8');
      expect(html, `${rel} must link winui3.css`).toContain('winui3.css');
      for (const bad of FORBIDDEN_USER_COPY) {
        expect(html, `Forbidden word "${bad}" found in ${rel}`).not.toContain(bad);
      }
    }
  });

  it('verifies audit hardening: Excel live EMF preview, PocTaskPaneHost.EnsureVisible, WPS clean single-titlebar dialogs, modal bUseModal=true, non-popup toast, and dual-host taskpane settings/rollback wiring', () => {
    const settingsXaml = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Excel/Dialogs/SettingsDialog.xaml'), 'utf8');
    expect(settingsXaml).toContain('CmbExportFormat_SelectionChanged');

    const paneHostCs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Excel/TaskPane/PocTaskPaneHost.cs'), 'utf8');
    expect(paneHostCs).toContain('EnsureVisible');
    expect(paneHostCs).toContain('"墨语工作台"');
    expect(paneHostCs).not.toContain('专业图表助手');

    // Plan B: WPS ShowDialog pages must NOT render duplicate header bars under WPS native titlebar
    const wpsDialogPages = [
      'src/InkCraft.Wps/settings.html',
      'src/InkCraft.Wps/about.html',
      'src/InkCraft.Wps/wizard.html',
      'src/InkCraft.Wps/trend-error.html',
      'src/InkCraft.Wps/choice-dialog.html',
      'src/InkCraft.Wps/export-dialog.html',
      'src/InkCraft.Wps/chart-params.html'
    ];
    for (const rel of wpsDialogPages) {
      const html = fs.readFileSync(path.join(REPO_ROOT, rel), 'utf8');
      expect(html, `${rel} must not duplicate native WPS titlebar`).not.toContain('winui-dialog-header');
      expect(html, `${rel} must not render duplicate close button`).not.toContain('winui-titlebar-close');
    }

    const wpsSettingsHtml = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/settings.html'), 'utf8');
    expect(wpsSettingsHtml).toContain('resetConfirmBar');
    expect(wpsSettingsHtml).toContain('btnCopyDiag');

    // WPS dialog bridge must pass bUseModal=true and never pop up ShowDialog for toast notices
    const bridgeTs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/src/ui/wpsDialogBridge.ts'), 'utf8');
    expect(bridgeTs).toContain('publishWpsToastNotice');
    expect(bridgeTs).not.toContain('showWpsToastDialog');
    expect(bridgeTs).not.toContain('width, height, false');

    // Plan A: WPS TaskPane provides frameless Pivot tabs (workbench / settings / about) + inline toast
    const wpsTaskPaneHtml = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/taskpane.html'), 'utf8');
    expect(wpsTaskPaneHtml).toContain('tab-workbench');
    expect(wpsTaskPaneHtml).toContain('tab-settings');
    expect(wpsTaskPaneHtml).toContain('tab-about');
    expect(wpsTaskPaneHtml).toContain('toastBanner');

    const ribbonHandlersTs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/src/ribbonHandlers.ts'), 'utf8');
    expect(ribbonHandlersTs).toContain('requestWpsTaskPaneTab');
    expect(ribbonHandlersTs).toContain('publishWpsToastNotice');

    // Dual-host TaskPanes must apply user settings & capture rollback snapshots
    const wpsTaskPaneTs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/src/taskpane.ts'), 'utf8');
    expect(wpsTaskPaneTs).toContain('loadWpsSettings');
    expect(wpsTaskPaneTs).toContain('applyWpsRenderPreferences');
    expect(wpsTaskPaneTs).toContain('captureAndRestoreWpsStyle');

    const excelTaskPaneCs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml.cs'), 'utf8');
    expect(excelTaskPaneCs).toContain('ApplyRenderPreferences');
    expect(excelTaskPaneCs).toContain('CaptureBeforeMutation');

    // Excel Win11 chrome collapses redundant inner XAML border when DWM rounded border succeeds
    const chromeCs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Excel/UI/Win11WindowChrome.cs'), 'utf8');
    expect(chromeCs).toContain('new Thickness(0)');
  });

  it('enforces complete Ribbon tooltips on BOTH Excel & WPS, WPS PluginStorage IPC, non-silent feedback, and Excel host-anchored Toast', () => {
    // 1. Both Excel Ribbon.xml and WPS ribbon.xml must have screentip AND supertip on every button & menu
    for (const rel of ['src/InkCraft.Excel/Ribbon/Ribbon.xml', 'src/InkCraft.Wps/ribbon.xml']) {
      const xml = fs.readFileSync(path.join(REPO_ROOT, rel), 'utf8');
      const controls = Array.from(xml.matchAll(/<(button|menu)\s+([^>]+)>/g));
      expect(controls.length, `${rel} should declare at least 25 controls`).toBeGreaterThanOrEqual(25);
      for (const m of controls) {
        const attrs = m[2];
        const id = /id="([^"]+)"/.exec(attrs)?.[1] ?? 'unknown';
        expect(attrs, `${rel} control ${id} missing screentip`).toMatch(/\bscreentip="[^"]+"/);
        expect(attrs, `${rel} control ${id} missing supertip`).toMatch(/\bsupertip="[^"]+"/);
      }
    }

    // 2. WPS cross-window dialog bridge & settings store must prioritize window.wps.PluginStorage over localStorage (file:// isolation fix)
    const bridgeTs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/src/ui/wpsDialogBridge.ts'), 'utf8');
    expect(bridgeTs).toContain('PluginStorage');
    expect(bridgeTs).toContain('readBridgeItem');
    expect(bridgeTs).toContain('writeBridgeItem');

    const wpsSettingsStoreTs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/src/config/wpsSettingsStore.ts'), 'utf8');
    expect(wpsSettingsStoreTs).toContain('PluginStorage');

    // 3. WPS ribbonHandlers must never drop success feedback silently when TaskPane is closed, and must guard OnTrendOrErrorBar
    const ribbonHandlersTs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/src/ribbonHandlers.ts'), 'utf8');
    expect(ribbonHandlersTs).toContain('taskPaneInstance?.Visible');
    expect(ribbonHandlersTs).toContain('showWpsActionFeedback');

    // 4. Excel WinUiToastWindow must anchor inside active Excel window via GetWindowRect & attach Excel owner
    const toastCs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Excel/UI/WinUiToastWindow.xaml.cs'), 'utf8');
    expect(toastCs).toContain('GetWindowRect');
    expect(toastCs).toContain('attachExcelOwner: true');
  });

  it('reproduces and prevents WPS nativex.dll Illegal invocation when calling window.wps.ShowDialog (never detach native C++ methods)', async () => {
    // 1. Static guard: never detach window.wps.ShowDialog / CreateTaskPane into a standalone variable
    const bridgeTs = fs.readFileSync(path.join(REPO_ROOT, 'src/InkCraft.Wps/src/ui/wpsDialogBridge.ts'), 'utf8');
    expect(bridgeTs).not.toMatch(/const\s+\w+\s*=\s*window\.wps\?\.(ShowDialog|CreateTaskPane)/);
    expect(bridgeTs).toContain('window.wps.ShowDialog(');

    // 2. Runtime strict `this`-binding test simulating WPS 12 nativex.dll C++ host object
    const calls: Array<{ url: string; title: string; bUseModal?: boolean }> = [];
    const storage = new Map<string, string>();
    const wpsHost: any = {
      PluginStorage: {
        getItem(k: string) {
          if (this !== wpsHost.PluginStorage) throw new TypeError('Illegal invocation on PluginStorage.getItem');
          return storage.get(k) ?? '';
        },
        setItem(k: string, v: string) {
          if (this !== wpsHost.PluginStorage) throw new TypeError('Illegal invocation on PluginStorage.setItem');
          storage.set(k, v);
        }
      },
      ShowDialog(url: string, title: string, _w: number, _h: number, bUseModal?: boolean) {
        if (this !== wpsHost) throw new TypeError('Illegal invocation on wps.ShowDialog');
        calls.push({ url, title, bUseModal });
      }
    };
    const prevWindow = (globalThis as any).window;
    (globalThis as any).window = {
      location: { href: 'file:///C:/Users/Test/InkCraft/index.html' },
      wps: wpsHost
    };
    try {
      const { showWpsMessageDialog, openWpsExportDialog } = await import('../../src/InkCraft.Wps/src/ui/wpsDialogBridge');
      expect(() => showWpsMessageDialog('墨语 · 排列图', '测试提示', 'warning')).not.toThrow();
      expect(() => openWpsExportDialog('C:\\Users\\Public\\test.png')).not.toThrow();
      expect(calls.length).toBe(2);
      expect(calls[0].url).toContain('choice-dialog.html');
      expect(calls[0].bUseModal).toBe(true);
      expect(calls[1].url).toContain('export-dialog.html');
    } finally {
      (globalThis as any).window = prevWindow;
    }
  });

  it('enforces M2 whole-branch polish: fluent_modern engine defaults and dynamic PrimaryZhFont in aux writers', () => {
    const engineFiles = [
      'src/InkCraft.Excel/Engine/ExcelChartRefreshEngine.cs',
      'src/InkCraft.Excel/Engine/ExcelChartAudit.cs',
      'src/InkCraft.Wps/src/engine/wpsChartRefreshEngine.ts',
      'src/InkCraft.Wps/src/engine/wpsChartAudit.ts'
    ];
    for (const rel of engineFiles) {
      const content = fs.readFileSync(path.join(REPO_ROOT, rel), 'utf8');
      expect(content, `${rel} should use fluent_modern default instead of legacy ink_blue_orange`).not.toContain('ink_blue_orange');
    }

    const auxFiles = [
      'src/InkCraft.Excel/Engine/ExcelTransactionalAuxManager.cs',
      'src/InkCraft.Wps/src/engine/wpsTransactionalAuxManager.ts',
      'src/InkCraft.Wps/src/poc2/wpsAuxWriter.ts'
    ];
    for (const rel of auxFiles) {
      const content = fs.readFileSync(path.join(REPO_ROOT, rel), 'utf8');
      expect(content, `${rel} must not hardcode 微软雅黑 font`).not.toContain('微软雅黑');
    }
  });

  it('executes ALL 34 WPS Ribbon onAction handlers in strict-this nativex.dll VM sandbox with zero Illegal invocation and zero stale 0.1.0-m2 tags', () => {
    const bundlePath = path.join(REPO_ROOT, 'src', 'InkCraft.Wps', 'dist', 'ribbonHandlers.js');
    expect(fs.existsSync(bundlePath), 'Run npm run build before verifying WPS dist bundle').toBe(true);
    const wpsXml = fs.readFileSync(path.join(REPO_ROOT, 'src', 'InkCraft.Wps', 'ribbon.xml'), 'utf8');
    const actionNames = Array.from(wpsXml.matchAll(/onAction="([^"]+)"/g)).map((m) => m[1]);
    expect(actionNames.length).toBeGreaterThanOrEqual(34);

    const storage = new Map<string, string>();
    const wpsHost: any = {
      PluginStorage: {
        getItem(k: string) {
          if (this !== wpsHost.PluginStorage) throw new TypeError('Illegal invocation on PluginStorage.getItem');
          return storage.get(k) ?? '';
        },
        setItem(k: string, v: string) {
          if (this !== wpsHost.PluginStorage) throw new TypeError('Illegal invocation on PluginStorage.setItem');
          storage.set(k, v);
        }
      },
      EtApplication() {
        if (this !== wpsHost) throw new TypeError('Illegal invocation on wps.EtApplication');
        return { Version: '12.1.0.16417', ActiveWorkbook: null, ActiveSheet: null, ActiveChart: null, Selection: null, ScreenUpdating: true };
      },
      CreateTaskPane(url: string) {
        if (this !== wpsHost) throw new TypeError('Illegal invocation on wps.CreateTaskPane');
        expect(url).toContain('taskpane.html');
        return { Visible: true, Width: 370 };
      },
      ShowDialog(url: string, _title: string, _w: number, _h: number, bUseModal?: boolean) {
        if (this !== wpsHost) throw new TypeError('Illegal invocation on wps.ShowDialog');
        expect(url).not.toContain('#');
        expect(url).not.toContain('?');
        expect(bUseModal).toBe(true);
      }
    };

    const sandbox: any = {
      window: { location: { href: 'file:///C:/Users/Test/AppData/Roaming/kingsoft/wps/jsaddons/inkcraft/index.html' }, wps: wpsHost },
      console,
      Date,
      JSON,
      Math,
      Number,
      String,
      Array,
      Object,
      Map,
      Set,
      Error,
      TypeError
    };
    sandbox.globalThis = sandbox;
    vm.runInNewContext(fs.readFileSync(bundlePath, 'utf8'), sandbox, { filename: 'ribbonHandlers.js' });

    for (const fnName of actionNames) {
      const fn = sandbox.window[fnName];
      expect(typeof fn, `WPS ribbon handler window.${fnName} missing`).toBe('function');
      expect(() => fn(), `WPS ribbon handler window.${fnName} threw under strict nativex.dll binding`).not.toThrow();
    }

    // Release hygiene: zero stale 0.1.0-m2 badges across runtime UI & installer
    for (const rel of [
      'installer/InkCraft.iss',
      'src/InkCraft.Excel/Ribbon/InkCraftRibbon.cs',
      'src/InkCraft.Excel/Dialogs/AboutDialog.xaml',
      'src/InkCraft.Excel/Dialogs/SettingsDialog.xaml',
      'src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml',
      'src/InkCraft.Wps/about.html',
      'src/InkCraft.Wps/settings.html',
      'src/InkCraft.Wps/taskpane.html'
    ]) {
      const text = fs.readFileSync(path.join(REPO_ROOT, rel), 'utf8');
      expect(text, `Stale 0.1.0-m2 version string remaining in ${rel}`).not.toContain('0.1.0-m2');
    }
  });
});
