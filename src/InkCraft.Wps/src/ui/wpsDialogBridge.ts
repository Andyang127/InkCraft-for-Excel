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
export const WPS_CHART_PARAMS_REQ_KEY = 'inkcraft.chartparams.req.v1';
export const WPS_CHART_PARAMS_RES_KEY = 'inkcraft.chartparams.res.v1';

export interface WpsChartParamsRequest {
  chartType: string;
  defaultAuxMode: 'dedicatedSheet' | 'sameSheetRight';
  defaultIncludeHiddenRows: boolean;
  hasExistingManaged?: boolean;
  existingGroupId?: string;
}

export interface WpsChartParamsResponse {
  action: 'cancel' | 'create' | 'reedit' | 'delete';
  auxMode: 'dedicatedSheet' | 'sameSheetRight';
  includeHiddenRows: boolean;
  params: Record<string, string | number | boolean>;
}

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

export function writeBridgeItem(key: string, payload: unknown): void {
  const json = JSON.stringify(payload);
  try {
    window.wps?.PluginStorage?.setItem(key, json);
  } catch {
    // ignore if PluginStorage unavailable
  }
  try {
    window.localStorage?.setItem(key, json);
  } catch {
    // ignore in file:// restricted environments
  }
}

export function readBridgeItem<T>(key: string): T | null {
  try {
    const rawPlugin = window.wps?.PluginStorage?.getItem(key);
    if (rawPlugin && rawPlugin.trim()) {
      return JSON.parse(rawPlugin) as T;
    }
  } catch {
    // fall through to localStorage
  }
  try {
    const rawLocal = window.localStorage?.getItem(key);
    if (rawLocal && rawLocal.trim()) {
      return JSON.parse(rawLocal) as T;
    }
  } catch {
    // ignore
  }
  return null;
}

export function removeBridgeItem(key: string): void {
  try {
    window.wps?.PluginStorage?.setItem(key, '');
  } catch {
    // ignore
  }
  try {
    window.localStorage?.removeItem(key);
  } catch {
    // ignore
  }
}

function readAndClearResult<T>(key: string, expectedId: string): T | null {
  const parsed = readBridgeItem<T & { id?: string }>(key);
  removeBridgeItem(key);
  if (parsed && parsed.id === expectedId) return parsed;
  return null;
}

function showHtmlDialog(
  page: string,
  title: string,
  width: number,
  height: number,
  bUseModal = true
): boolean {
  if (typeof window === 'undefined' || !window.wps || typeof window.wps.ShowDialog !== 'function') {
    return false;
  }
  // Ensure WPS ScreenUpdating is enabled before displaying any dialog
  try {
    const app = window.wps.EtApplication?.() ?? (window as any).Application;
    if (app && app.ScreenUpdating === false) {
      app.ScreenUpdating = true;
    }
  } catch {
    // ignore
  }
  // Keep URL 100% clean (no query/hash on file:/// paths so WPS ShowDialog file existence checks never reject it).
  const url = `${getPluginBaseUrl()}${page}`;
  // CRITICAL: Invoke directly on window.wps — detaching C++ bound methods throws Illegal invocation in WPS nativex.dll
  window.wps.ShowDialog(url, title, width, height, bUseModal);
  return true;
}

export function readHashPayload<T>(prefix: string): T | null {
  try {
    const rawHash = typeof window !== 'undefined' ? window.location?.hash || '' : '';
    const token = `#${prefix}=`;
    if (!rawHash.startsWith(token)) return null;
    const decoded = decodeURIComponent(rawHash.slice(token.length));
    return JSON.parse(decoded) as T;
  } catch {
    return null;
  }
}

export function publishWpsToastNotice(title: string, body: string): void {
  const payload: WpsToastPayload = {
    id: `toast_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
    title,
    body,
    timestamp: Date.now()
  };
  writeBridgeItem(WPS_TOAST_KEY, payload);
}

export function requestWpsTaskPaneTab(tab: WpsTaskPaneTab): void {
  const payload: WpsTaskPaneTabRequest = {
    tab,
    timestamp: Date.now()
  };
  writeBridgeItem(WPS_TASKPANE_TAB_KEY, payload);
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
  writeBridgeItem(WPS_DIALOG_REQ_KEY, req);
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
  writeBridgeItem(WPS_DIALOG_REQ_KEY, req);
  removeBridgeItem(WPS_DIALOG_RES_KEY);
  const opened = showHtmlDialog('choice-dialog.html', title, 450, 290, true);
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
  writeBridgeItem(WPS_DIALOG_REQ_KEY, req);
  removeBridgeItem(WPS_DIALOG_RES_KEY);
  const estHeight = Math.min(480, 220 + choices.length * 72);
  const opened = showHtmlDialog('choice-dialog.html', title, 460, estHeight, true);
  if (!opened) return null;
  const res = readAndClearResult<WpsChoiceDialogResult>(WPS_DIALOG_RES_KEY, id);
  return res?.confirmed && res.selectedKey ? res.selectedKey : null;
}

export function openWpsExportDialog(defaultPath: string): void {
  const payload = { defaultPath };
  writeBridgeItem(WPS_EXPORT_REQ_KEY, payload);
  showHtmlDialog('export-dialog.html', '墨语 · 导出图表', 470, 330, true);
}

export function openWpsChartParamsDialog(req: WpsChartParamsRequest, title: string): WpsChartParamsResponse | null {
  writeBridgeItem(WPS_CHART_PARAMS_REQ_KEY, req);
  removeBridgeItem(WPS_CHART_PARAMS_RES_KEY);
  const opened = showHtmlDialog('chart-params.html', `墨语 · ${title}`, 520, req.hasExistingManaged ? 560 : 490, true);
  if (!opened) return null;
  const res = readBridgeItem<WpsChartParamsResponse>(WPS_CHART_PARAMS_RES_KEY);
  removeBridgeItem(WPS_CHART_PARAMS_RES_KEY);
  return res ?? null;
}
