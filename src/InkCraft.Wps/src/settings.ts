import {
  DEFAULT_WPS_SETTINGS,
  formatWpsExportFileName,
  loadWpsSettings,
  saveWpsSettings,
  type WpsInkCraftSettings
} from './config/wpsSettingsStore';
import { getTheme, normalizeThemeId } from './styling/themeRegistry';

function getSettingsPath(): string {
  try {
    const env = (window.wps as any)?.Env;
    const base = typeof env?.GetAppDataPath === 'function' ? String(env.GetAppDataPath()) : '';
    return base ? `${base}\\InkCraft\\settings.json` : '';
  } catch {
    return '';
  }
}

function initSettingsPage(): void {
  const navList = document.getElementById('navList');
  const statusEl = document.getElementById('statusMsg');
  const storageHint = document.getElementById('storageHint');
  const swatchPreview = document.getElementById('swatchPreview');
  const filePreview = document.getElementById('filePreview');

  const selTheme = document.getElementById('selTheme') as HTMLSelectElement | null;
  const selCanvasPreset = document.getElementById('selCanvasPreset') as HTMLSelectElement | null;
  const selFontFamily = document.getElementById('selFontFamily') as HTMLSelectElement | null;
  const chkAutoPolish = document.getElementById('chkAutoPolish') as HTMLInputElement | null;
  const chkShowLabels = document.getElementById('chkShowLabels') as HTMLInputElement | null;

  const selAuxMode = document.getElementById('selAuxMode') as HTMLSelectElement | null;
  const chkHideAux = document.getElementById('chkHideAux') as HTMLInputElement | null;
  const chkIncludeHidden = document.getElementById('chkIncludeHidden') as HTMLInputElement | null;
  const selRollbackCap = document.getElementById('selRollbackCap') as HTMLSelectElement | null;

  const selExportDpi = document.getElementById('selExportDpi') as HTMLSelectElement | null;
  const txtFileTemplate = document.getElementById('txtFileTemplate') as HTMLInputElement | null;
  const selFeedbackMode = document.getElementById('selFeedbackMode') as HTMLSelectElement | null;
  const chkAutoOpenPane = document.getElementById('chkAutoOpenPane') as HTMLInputElement | null;
  const selLogLevel = document.getElementById('selLogLevel') as HTMLSelectElement | null;

  const settingsCtx = { settingsPath: getSettingsPath() };

  const renderSwatches = (themeId: string) => {
    if (!swatchPreview) return;
    swatchPreview.innerHTML = '';
    const theme = getTheme(themeId);
    for (const hex of theme.seriesHex) {
      const box = document.createElement('span');
      box.className = 'winui-swatch';
      box.style.backgroundColor = hex;
      box.title = hex;
      swatchPreview.appendChild(box);
    }
    const label = document.createElement('span');
    label.style.fontSize = '10.5px';
    label.style.color = 'var(--winui-text-muted)';
    label.style.marginLeft = '4px';
    label.textContent = `主色 ${theme.seriesHex[0]} · 告警 ${theme.alertHex}`;
    swatchPreview.appendChild(label);
  };

  const updatePreview = () => {
    if (!filePreview) return;
    const sample = formatWpsExportFileName(txtFileTemplate?.value, 'pareto', 'png');
    filePreview.textContent = `命名示例：${sample}`;
  };

  const bind = (s: WpsInkCraftSettings) => {
    const normTheme = normalizeThemeId(s.defaultThemeId);
    if (selTheme) selTheme.value = normTheme;
    if (selCanvasPreset) selCanvasPreset.value = s.defaultCanvasPreset;
    if (selFontFamily) selFontFamily.value = s.defaultFontFamily;
    if (chkAutoPolish) chkAutoPolish.checked = s.autoApplyPolishOnCreate;
    if (chkShowLabels) chkShowLabels.checked = s.showDataLabelsByDefault;

    if (selAuxMode) selAuxMode.value = s.defaultAuxMode;
    if (chkHideAux) chkHideAux.checked = s.hideDedicatedAuxSheet;
    if (chkIncludeHidden) chkIncludeHidden.checked = s.includeHiddenRows;
    if (selRollbackCap) selRollbackCap.value = String(s.styleRollbackCapacity);

    if (selExportDpi) selExportDpi.value = String(s.defaultExportDpi);
    if (txtFileTemplate) txtFileTemplate.value = s.exportFileNameTemplate;
    if (selFeedbackMode) selFeedbackMode.value = s.successFeedbackMode;
    if (chkAutoOpenPane) chkAutoOpenPane.checked = s.autoOpenTaskPaneOnCreate;
    if (selLogLevel) selLogLevel.value = s.logLevel;

    renderSwatches(normTheme);
    updatePreview();
  };

  const { settings, storageBackend } = loadWpsSettings(settingsCtx);
  if (storageHint) storageHint.textContent = `存储后端：${storageBackend} · 零数据上传`;
  bind(settings);

  selTheme?.addEventListener('change', () => renderSwatches(selTheme.value));
  txtFileTemplate?.addEventListener('input', updatePreview);

  const pages = ['appearance', 'data', 'export', 'diagnostics', 'about'];
  navList?.addEventListener('click', (ev) => {
    const target = (ev.target as HTMLElement | null)?.closest('.winui-nav-item') as HTMLElement | null;
    const page = target?.dataset.page;
    if (!page) return;
    navList.querySelectorAll('.winui-nav-item').forEach((el) => el.classList.remove('active'));
    target.classList.add('active');
    for (const p of pages) {
      document.getElementById(`page-${p}`)?.classList.toggle('hidden', p !== page);
    }
  });

  const copyText = (text: string, msg: string) => {
    try {
      if (navigator.clipboard?.writeText) {
        void navigator.clipboard.writeText(text);
      }
      if (statusEl) statusEl.textContent = msg;
    } catch {
      if (statusEl) statusEl.textContent = text;
    }
  };

  document.getElementById('btnCopyEmail')?.addEventListener('click', () => copyText('ypj127@163.com', '✓ 已复制邮箱 ypj127@163.com'));
  document.getElementById('btnCopyRepo')?.addEventListener('click', () => copyText('https://github.com/Andyang127/InkCraft-for-Excel', '✓ 已复制 GitHub 仓库地址'));
  document.getElementById('btnCopyDiag')?.addEventListener('click', () => {
    const version = ((window.wps as any)?.EtApplication?.() ?? (window as any).Application)?.Version ?? 'unknown';
    const cur = loadWpsSettings(settingsCtx);
    const diag = [
      'Plugin: InkCraft v0.1.0',
      `Host: WPS 表格 ${version}`,
      `SettingsStore: ${cur.storageBackend}`,
      `Theme: ${cur.settings.defaultThemeId} | Aux: ${cur.settings.defaultAuxMode} | Font: ${cur.settings.defaultFontFamily} | DPI: ${cur.settings.defaultExportDpi}`,
      'Privacy: Offline-only (Zero network telemetry)'
    ].join('\n');
    copyText(diag, '✓ 已复制脱敏环境诊断信息至剪贴板');
  });

  const resetConfirmBar = document.getElementById('resetConfirmBar');
  document.getElementById('btnReset')?.addEventListener('click', () => {
    resetConfirmBar?.classList.remove('hidden');
  });
  document.getElementById('btnCancelReset')?.addEventListener('click', () => {
    resetConfirmBar?.classList.add('hidden');
  });
  document.getElementById('btnConfirmReset')?.addEventListener('click', () => {
    saveWpsSettings({ ...DEFAULT_WPS_SETTINGS }, settingsCtx);
    bind({ ...DEFAULT_WPS_SETTINGS });
    resetConfirmBar?.classList.add('hidden');
    if (statusEl) statusEl.textContent = '✓ 已恢复全部默认设置';
  });

  document.getElementById('btnSave')?.addEventListener('click', () => {
    const dpiNum = Number(selExportDpi?.value ?? 300);
    const capNum = Number(selRollbackCap?.value ?? 20);
    const updated: WpsInkCraftSettings = {
      schemaVersion: 1,
      defaultThemeId: selTheme?.value || 'fluent_modern',
      defaultCanvasPreset: selCanvasPreset?.value || 'standard_report',
      defaultFontFamily: selFontFamily?.value || 'Microsoft YaHei UI',
      autoApplyPolishOnCreate: Boolean(chkAutoPolish?.checked),
      showDataLabelsByDefault: Boolean(chkShowLabels?.checked),
      defaultAuxMode: selAuxMode?.value === 'dedicatedSheet' ? 'dedicatedSheet' : 'sameSheetRight',
      hideDedicatedAuxSheet: Boolean(chkHideAux?.checked),
      includeHiddenRows: Boolean(chkIncludeHidden?.checked),
      styleRollbackCapacity: capNum === 5 || capNum === 10 ? capNum : 20,
      defaultExportDpi: dpiNum === 150 || dpiNum === 600 ? dpiNum : 300,
      defaultExportFormat: 'png',
      exportFileNameTemplate: (txtFileTemplate?.value ?? '').trim() || 'InkCraft_{ChartType}_{Date}',
      successFeedbackMode: selFeedbackMode?.value === 'dialog' ? 'dialog' : 'toast',
      autoOpenTaskPaneOnCreate: Boolean(chkAutoOpenPane?.checked),
      logLevel: selLogLevel?.value === 'Error' || selLogLevel?.value === 'Info' ? selLogLevel.value : 'Warn'
    };
    saveWpsSettings(updated, settingsCtx);
    window.close();
  });

  const closeFn = () => window.close();
  document.getElementById('btnCancel')?.addEventListener('click', closeFn);
  document.getElementById('btnTitleClose')?.addEventListener('click', closeFn);
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeFn();
  });
}

if (typeof document !== 'undefined') {
  document.addEventListener('DOMContentLoaded', initSettingsPage);
}
