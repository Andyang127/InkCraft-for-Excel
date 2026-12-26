import { loadWpsSettings } from './config/wpsSettingsStore';

function initAbout(): void {
  const diagEl = document.getElementById('diagText');
  const statusEl = document.getElementById('copyStatus');
  const version = (window.wps?.EtApplication?.() ?? (window as any).Application)?.Version ?? 'unknown';
  const { settings, storageBackend } = loadWpsSettings();

  const diag = [
    'Plugin: InkCraft v0.1.0',
    `Host: WPS 表格 ${version}`,
    `SettingsStore: ${storageBackend}`,
    `Theme: ${settings.defaultThemeId} | Aux: ${settings.defaultAuxMode} | DPI: ${settings.defaultExportDpi}`,
    'Privacy: Offline-only (Zero network telemetry)'
  ].join('\n');

  if (diagEl) diagEl.textContent = diag;

  const copy = (text: string, msg: string) => {
    try {
      if (navigator.clipboard?.writeText) void navigator.clipboard.writeText(text);
      if (statusEl) statusEl.textContent = msg;
    } catch {
      if (statusEl) statusEl.textContent = msg;
    }
  };

  document.getElementById('btnCopyDiag')?.addEventListener('click', () => copy(diag, '✓ 已复制脱敏诊断信息'));
  document.getElementById('btnCopyRepo')?.addEventListener('click', () => copy('https://github.com/Andyang127/InkCraft-for-Excel', '✓ 已复制 GitHub 仓库地址'));

  const closeFn = () => window.close();
  document.getElementById('btnClose')?.addEventListener('click', closeFn);
  document.getElementById('btnTitleClose')?.addEventListener('click', closeFn);
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeFn();
  });
}

if (typeof document !== 'undefined') {
  document.addEventListener('DOMContentLoaded', initAbout);
}
