export type WpsDialogSeverity = 'info' | 'success' | 'warning' | 'error';

export interface WpsChoiceOption {
  key: string;
  title: string;
  description?: string;
  badge?: string;
}

export interface WpsChoiceDialogRequest {
  id: string;
  title: string;
  heading: string;
  body: string;
  severity: WpsDialogSeverity;
  mode: 'message' | 'confirm' | 'choice';
  primaryText?: string;
  secondaryText?: string;
  isDestructive?: boolean;
  warnings?: string[];
  choices?: WpsChoiceOption[];
  autoCloseMs?: number;
}

export interface WpsChoiceDialogResult {
  id: string;
  confirmed: boolean;
  selectedKey?: string;
}

export const WPS_DIALOG_REQ_KEY = 'inkcraft.dialog.req.v1';
export const WPS_DIALOG_RES_KEY = 'inkcraft.dialog.res.v1';
export const WPS_EXPORT_REQ_KEY = 'inkcraft.export.req.v1';
export const WPS_TOAST_KEY = 'inkcraft.toast.v1';
export const WPS_TASKPANE_TAB_KEY = 'inkcraft.taskpane.tab.v1';

export type WpsTaskPaneTab = 'workbench' | 'settings' | 'about';

export interface WpsToastPayload {
  id: string;
  title: string;
  body: string;
  timestamp: number;
}

export interface WpsTaskPaneTabRequest {
  tab: WpsTaskPaneTab;
  timestamp: number;
}

function getPluginBaseUrl(): string {
  if (typeof window === 'undefined' || !window.location?.href) return '';
  const href = window.location.href;
  return href.substring(0, href.lastIndexOf('/') + 1);
}

function writeStorage(key: string, payload: unknown): void {
  try {
    window.localStorage?.setItem(key, JSON.stringify(payload));
  } catch {
    // ignore in restricted environments
  }
}

function readAndClearResult<T>(key: string, expectedId: string): T | null {
  try {
    const raw = window.localStorage?.getItem(key);
    window.localStorage?.removeItem(key);
    if (!raw) return null;
    const parsed = JSON.parse(raw) as T & { id?: string };
    if (parsed && parsed.id === expectedId) return parsed;
  } catch {
    // ignore
  }
  return null;
}

function showHtmlDialog(page: string, title: string, width: number, height: number, bUseModal = true): boolean {
  const showDialog = window.wps?.ShowDialog;
  if (typeof showDialog !== 'function') return false;
  showDialog(`${getPluginBaseUrl()}${page}`, title, width, height, bUseModal);
  return true;
}

export function publishWpsToastNotice(title: string, body: string): void {
  const payload: WpsToastPayload = {
    id: `toast_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    title,
    body,
    timestamp: Date.now()
  };
  writeStorage(WPS_TOAST_KEY, payload);
}

export function requestWpsTaskPaneTab(tab: WpsTaskPaneTab): void {
  const payload: WpsTaskPaneTabRequest = {
    tab,
    timestamp: Date.now()
  };
  writeStorage(WPS_TASKPANE_TAB_KEY, payload);
}

export function showWpsMessageDialog(
  title: string,
  body: string,
  severity: WpsDialogSeverity = 'info',
  warnings?: string[]
): void {
  const id = `msg_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
  const req: WpsChoiceDialogRequest = {
    id,
    title,
    heading: title,
    body,
    severity,
    mode: 'message',
    primaryText: '知道了',
    warnings
  };
  writeStorage(WPS_DIALOG_REQ_KEY, req);
  showHtmlDialog('choice-dialog.html', title, 440, warnings && warnings.length > 0 ? 320 : 240, true);
}

export function showWpsConfirmDialog(
  title: string,
  heading: string,
  body: string,
  primaryText = '确认',
  secondaryText = '取消',
  isDestructive = false
): boolean {
  const id = `cfm_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
  const req: WpsChoiceDialogRequest = {
    id,
    title,
    heading,
    body,
    severity: isDestructive ? 'warning' : 'info',
    mode: 'confirm',
    primaryText,
    secondaryText,
    isDestructive
  };
  writeStorage(WPS_DIALOG_REQ_KEY, req);
  try { window.localStorage?.removeItem(WPS_DIALOG_RES_KEY); } catch { /* ignore */ }
  const opened = showHtmlDialog('choice-dialog.html', title, 450, 290);
  if (!opened) return false;
  const res = readAndClearResult<WpsChoiceDialogResult>(WPS_DIALOG_RES_KEY, id);
  return Boolean(res?.confirmed);
}

export function showWpsChoiceCardsDialog(
  title: string,
  heading: string,
  body: string,
  choices: WpsChoiceOption[],
  cancelText = '取消'
): string | null {
  const id = `chc_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`;
  const req: WpsChoiceDialogRequest = {
    id,
    title,
    heading,
    body,
    severity: 'info',
    mode: 'choice',
    secondaryText: cancelText,
    choices
  };
  writeStorage(WPS_DIALOG_REQ_KEY, req);
  try { window.localStorage?.removeItem(WPS_DIALOG_RES_KEY); } catch { /* ignore */ }
  const estHeight = Math.min(480, 220 + choices.length * 72);
  const opened = showHtmlDialog('choice-dialog.html', title, 460, estHeight);
  if (!opened) return null;
  const res = readAndClearResult<WpsChoiceDialogResult>(WPS_DIALOG_RES_KEY, id);
  return res?.confirmed && res.selectedKey ? res.selectedKey : null;
}

export function openWpsExportDialog(defaultPath: string): void {
  writeStorage(WPS_EXPORT_REQ_KEY, { defaultPath });
  showHtmlDialog('export-dialog.html', '墨语 · 导出图表', 470, 330);
}
