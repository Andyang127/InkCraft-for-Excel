import {
  DEFAULT_WPS_SETTINGS,
  formatWpsExportFileName,
  loadWpsSettings,
  saveWpsSettings,
  type WpsInkCraftSettings
} from './config/wpsSettingsStore';
import { applyWpsDirectLabels, applyWpsOneClickPolish } from './engine/wpsChartAudit';
import {
  checkWpsChartDirty,
  clearWpsRangeVisual,
  createWpsChartFromSelection,
  deleteWpsManagedObjectOrGroup,
  refreshWpsChart,
  type CreateChartRequest
} from './engine/wpsChartRefreshEngine';
import { attachWpsChartMetadata, extractWpsMetadata } from './poc2/wpsAuxWriter';
import { getTheme, normalizeThemeId } from './styling/themeRegistry';
import { applyWpsRenderPreferences, restyleWpsChart } from './styling/wpsChartThemeStyler';
import { captureAndRestoreWpsStyle, globalWpsStyleSnapshotStore } from './styling/wpsStyleRollbackManager';
import { resolveTaskPaneViewState, type TaskPaneViewState } from './taskpaneState';
import {
  openWpsExportDialog,
  readBridgeItem,
  showWpsConfirmDialog,
  WPS_TASKPANE_TAB_KEY,
  WPS_TOAST_KEY,
  type WpsTaskPaneTab,
  type WpsTaskPaneTabRequest,
  type WpsToastPayload
} from './ui/wpsDialogBridge';

let lastSignature = '';
let actionLocked = false;
let lastHandledToastId = '';
let lastHandledTabTs = 0;
let toastHideTimer: number | null = null;

function getSettingsContext() {
  let settingsPath = '';
  try {
    const env = (window.wps as any)?.Env;
    const localAppData = typeof env?.GetAppDataPath === 'function' ? String(env.GetAppDataPath()) : '';
    if (localAppData) settingsPath = `${localAppData}\\InkCraft\\settings.json`;
  } catch { /* fallback */ }
  return { settingsPath };
}

function applySettingsToRuntime(): WpsInkCraftSettings {
  const { settings } = loadWpsSettings(getSettingsContext());
  applyWpsRenderPreferences({
    fontFamily: settings.defaultFontFamily,
    autoPolish: settings.autoApplyPolishOnCreate,
    showDataLabels: settings.showDataLabelsByDefault
  });
  globalWpsStyleSnapshotStore.setCapacity(settings.styleRollbackCapacity);
  return settings;
}

function tryHideWpsAuxSheet(wb: any): void {
  try {
    const count = Number(wb?.Worksheets?.Count ?? 0);
    for (let i = 1; i <= count; i++) {
      const s = wb.Worksheets.Item(i);
      if (String(s?.Name ?? '').toLowerCase() === '_inkcraft_data') {
        s.Visible = 0;
        break;
      }
    }
  } catch { /* ignore */ }
}

function showInPaneToast(title: string, body: string): void {
  const banner = document.getElementById('toastBanner');
  const titleEl = document.getElementById('toastTitle');
  const bodyEl = document.getElementById('toastBody');
  if (!banner || !titleEl || !bodyEl) return;
  titleEl.textContent = title;
  bodyEl.textContent = body;
  banner.classList.remove('hidden');
  if (toastHideTimer !== null) window.clearTimeout(toastHideTimer);
  toastHideTimer = window.setTimeout(() => {
    banner.classList.add('hidden');
    toastHideTimer = null;
  }, 2800);
}

function setFeedback(text: string, isError = false): void {
  const el = document.getElementById('feedback');
  if (!el) return;
  el.textContent = text;
  el.className = isError ? 'msg err' : 'msg';
}

function toggleSection(id: string, visible: boolean): void {
  const el = document.getElementById(id);
  if (!el) return;
  el.classList.toggle('hidden', !visible);
}

function getWpsApp(): any {
  try {
    return window.wps?.EtApplication?.() ?? (window as any).Application ?? null;
  } catch {
    return (window as any).Application ?? null;
  }
}

function buildDiagnosticsText(): string {
  const version = getWpsApp()?.Version ?? 'unknown';
  const { settings, storageBackend } = loadWpsSettings(getSettingsContext());
  return [
    'Plugin: InkCraft v0.1.0',
    `Host: WPS 表格 ${version}`,
    `SettingsStore: ${storageBackend}`,
    `Theme: ${settings.defaultThemeId} | Aux: ${settings.defaultAuxMode} | Font: ${settings.defaultFontFamily}`,
    `DPI: ${settings.defaultExportDpi} | Feedback: ${settings.successFeedbackMode} | HiddenRows: ${settings.includeHiddenRows}`,
    'Privacy: Offline-only (Zero network telemetry)'
  ].join('\n');
}

function switchTab(tab: WpsTaskPaneTab): void {
  const tabs: WpsTaskPaneTab[] = ['workbench', 'settings', 'about'];
  for (const t of tabs) {
    document.getElementById(`tab-${t}`)?.classList.toggle('hidden', t !== tab);
  }
  document.querySelectorAll<HTMLButtonElement>('.pivot-bar button').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.tab === tab);
  });
  if (tab === 'about') {
    const pre = document.getElementById('aboutDiagPre');
    if (pre) pre.textContent = buildDiagnosticsText();
  }
}

function pollExternalSignals(): void {
  const req = readBridgeItem<WpsTaskPaneTabRequest>(WPS_TASKPANE_TAB_KEY);
  if (req && req.timestamp > lastHandledTabTs && (req.tab === 'workbench' || req.tab === 'settings' || req.tab === 'about')) {
    lastHandledTabTs = req.timestamp;
    switchTab(req.tab);
  }

  const payload = readBridgeItem<WpsToastPayload>(WPS_TOAST_KEY);
  if (payload && payload.id && payload.id !== lastHandledToastId && Date.now() - payload.timestamp < 8000) {
    lastHandledToastId = payload.id;
    showInPaneToast(payload.title, payload.body);
  }
}

function renderState(state: TaskPaneViewState, elapsedMs: number): void {
  const modeTitle = document.getElementById('modeTitle');
  const detail = document.getElementById('statusDetail');
  const latency = document.getElementById('latency');
  const dpi = Math.round((window.devicePixelRatio || 1) * 100);

  if (latency) latency.textContent = `同步耗时：${elapsedMs} ms | DPI：${dpi}%`;

  toggleSection('panelRange', state.mode === 'range');
  toggleSection('panelInkCraft', state.mode === 'inkcraft_chart');
  toggleSection('panelNative', state.mode === 'native_chart');

  if (state.mode === 'range') {
    if (modeTitle) modeTitle.textContent = `数据选区 · ${state.sheetName}`;
    if (detail) detail.textContent = `区域：${state.address}（${state.rows} 行 × ${state.cols} 列）`;
  } else if (state.mode === 'inkcraft_chart' && state.meta) {
    if (modeTitle) modeTitle.textContent = `墨语图表 · ${state.meta.chartType}`;
    if (detail) {
      detail.textContent = `源区：${state.meta.sourceSheet?.name ?? ''}!${state.meta.sourceRange} | 模式：${state.meta.refreshMode}`;
    }
    const themeSel = document.getElementById('selThemeEdit') as HTMLSelectElement | null;
    const presetSel = document.getElementById('selPresetEdit') as HTMLSelectElement | null;
    if (themeSel && state.meta.themeId) themeSel.value = normalizeThemeId(state.meta.themeId);
    if (presetSel && state.meta.canvasPreset) presetSel.value = state.meta.canvasPreset;
    const delBtn = document.getElementById('btnDeleteManaged');
    if (delBtn) {
      delBtn.textContent = state.meta.groupId ? '安全删除整组图表（含辅助区）' : '安全删除当前受控图表';
    }
    document.getElementById('deleteManagedConfirm')?.classList.add('hidden');
    const banner = document.getElementById('dirtyBanner');
    if (banner) {
      banner.textContent = '点击「检测源数据变更」或直接一键刷新';
      banner.className = 'banner ok';
    }
  } else if (state.mode === 'native_chart' && state.auditReport) {
    if (modeTitle) modeTitle.textContent = `原生图表 · 通过 ${state.auditReport.passCount} / 6 项规范`;
    if (detail) detail.textContent = `图表名称：${state.chartName ?? '(未命名)'}`;
    const ul = document.getElementById('auditList');
    if (ul) {
      ul.innerHTML = '';
      for (const item of state.auditReport.items) {
        const li = document.createElement('li');
        li.textContent = `${item.passed ? '✔' : '✘'} ${item.label} — ${item.detail}`;
        ul.appendChild(li);
      }
    }
  } else {
    if (modeTitle) modeTitle.textContent = '等待选区或图表切换...';
    if (detail) detail.textContent = '请选中数据区域或任意图表对象';
  }
}

function collectRangeVisualNames(app: any): string[] {
  const names: string[] = [];
  try {
    const wb = app?.ActiveWorkbook;
    const count = Number(wb?.Names?.Count ?? 0);
    for (let i = 1; i <= count; i++) {
      const nm = typeof wb.Names.Item === 'function' ? wb.Names.Item(i) : wb.Names(i);
      const n = String(nm?.Name ?? '');
      if (n.toLowerCase().startsWith('_inkcraft_range_')) names.push(n);
    }
  } catch { /* ignore */ }
  return names;
}

function renderRangeVisualPanel(names: string[]): void {
  toggleSection('panelRangeVisual', names.length > 0);
  const sel = document.getElementById('selRangeVisual') as HTMLSelectElement | null;
  if (!sel) return;
  const prev = sel.value;
  sel.innerHTML = '';
  for (const n of names) {
    const opt = document.createElement('option');
    opt.value = n;
    opt.textContent = n;
    sel.appendChild(opt);
  }
  if (prev && names.includes(prev)) sel.value = prev;
  if (names.length === 0) document.getElementById('clearRangeConfirm')?.classList.add('hidden');
}

function syncPassive(force = false): void {
  pollExternalSignals();
  const app = getWpsApp();
  if (!app) return;
  const t0 = performance.now();
  const state = resolveTaskPaneViewState(app as any);
  const rvNames = collectRangeVisualNames(app);
  const combinedSig = `${state.signature}|rv:${rvNames.join(',')}`;
  const elapsed = Math.round(performance.now() - t0);
  if (force || combinedSig !== lastSignature) {
    lastSignature = combinedSig;
    renderState(state, elapsed);
    renderRangeVisualPanel(rvNames);
  }
}

function withWriteLock(fn: () => void): void {
  if (actionLocked) {
    setFeedback('操作正在执行中，请稍候...', true);
    return;
  }
  actionLocked = true;
  try {
    fn();
  } catch (err) {
    setFeedback(err instanceof Error ? err.message : String(err), true);
  } finally {
    actionLocked = false;
  }
}

function getEmbeddedChartObject(app: any): any | null {
  try {
    const parent = app?.ActiveChart?.Parent;
    if (!parent || !parent.ShapeRange) return null;
    return parent;
  } catch {
    return null;
  }
}

function initInlineSettingsAndAbout(): void {
  const ctx = getSettingsContext();
  const cfgTheme = document.getElementById('cfgTheme') as HTMLSelectElement | null;
  const cfgCanvasPreset = document.getElementById('cfgCanvasPreset') as HTMLSelectElement | null;
  const cfgFontFamily = document.getElementById('cfgFontFamily') as HTMLSelectElement | null;
  const cfgAutoPolish = document.getElementById('cfgAutoPolish') as HTMLInputElement | null;
  const cfgShowLabels = document.getElementById('cfgShowLabels') as HTMLInputElement | null;
  const cfgAuxMode = document.getElementById('cfgAuxMode') as HTMLSelectElement | null;
  const cfgHideAux = document.getElementById('cfgHideAux') as HTMLInputElement | null;
  const cfgIncludeHidden = document.getElementById('cfgIncludeHidden') as HTMLInputElement | null;
  const cfgRollbackCap = document.getElementById('cfgRollbackCap') as HTMLSelectElement | null;
  const cfgExportDpi = document.getElementById('cfgExportDpi') as HTMLSelectElement | null;
  const cfgFileTemplate = document.getElementById('cfgFileTemplate') as HTMLInputElement | null;
  const cfgFeedbackMode = document.getElementById('cfgFeedbackMode') as HTMLSelectElement | null;
  const cfgAutoOpenPane = document.getElementById('cfgAutoOpenPane') as HTMLInputElement | null;
  const cfgLogLevel = document.getElementById('cfgLogLevel') as HTMLSelectElement | null;
  const cfgSwatches = document.getElementById('cfgSwatches');
  const cfgFilePreview = document.getElementById('cfgFilePreview');
  const cfgStorageHint = document.getElementById('cfgStorageHint');

  const renderSwatches = (themeId: string) => {
    if (!cfgSwatches) return;
    cfgSwatches.innerHTML = '';
    const theme = getTheme(themeId);
    for (const hex of theme.seriesHex) {
      const span = document.createElement('span');
      span.className = 'winui-swatch';
      span.style.backgroundColor = hex;
      span.title = hex;
      cfgSwatches.appendChild(span);
    }
  };

  const updatePreview = () => {
    if (!cfgFilePreview) return;
    cfgFilePreview.textContent = `示例：${formatWpsExportFileName(cfgFileTemplate?.value, 'pareto', 'png')}`;
  };

  const syncWorkbenchDefaults = (s: WpsInkCraftSettings) => {
    const selThemeCreate = document.getElementById('selThemeCreate') as HTMLSelectElement | null;
    const selPresetCreate = document.getElementById('selPresetCreate') as HTMLSelectElement | null;
    const selAuxMode = document.getElementById('selAuxMode') as HTMLSelectElement | null;
    const selThemeNative = document.getElementById('selThemeNative') as HTMLSelectElement | null;
    if (selThemeCreate) selThemeCreate.value = normalizeThemeId(s.defaultThemeId);
    if (selThemeNative) selThemeNative.value = normalizeThemeId(s.defaultThemeId);
    if (selPresetCreate) selPresetCreate.value = s.defaultCanvasPreset;
    if (selAuxMode) selAuxMode.value = s.defaultAuxMode;
  };

  const bindCfg = (s: WpsInkCraftSettings) => {
    const norm = normalizeThemeId(s.defaultThemeId);
    if (cfgTheme) cfgTheme.value = norm;
    if (cfgCanvasPreset) cfgCanvasPreset.value = s.defaultCanvasPreset;
    if (cfgFontFamily) cfgFontFamily.value = s.defaultFontFamily;
    if (cfgAutoPolish) cfgAutoPolish.checked = s.autoApplyPolishOnCreate;
    if (cfgShowLabels) cfgShowLabels.checked = s.showDataLabelsByDefault;
    if (cfgAuxMode) cfgAuxMode.value = s.defaultAuxMode;
    if (cfgHideAux) cfgHideAux.checked = s.hideDedicatedAuxSheet;
    if (cfgIncludeHidden) cfgIncludeHidden.checked = s.includeHiddenRows;
    if (cfgRollbackCap) cfgRollbackCap.value = String(s.styleRollbackCapacity);
    if (cfgExportDpi) cfgExportDpi.value = String(s.defaultExportDpi);
    if (cfgFileTemplate) cfgFileTemplate.value = s.exportFileNameTemplate;
    if (cfgFeedbackMode) cfgFeedbackMode.value = s.successFeedbackMode;
    if (cfgAutoOpenPane) cfgAutoOpenPane.checked = s.autoOpenTaskPaneOnCreate;
    if (cfgLogLevel) cfgLogLevel.value = s.logLevel;
    renderSwatches(norm);
    updatePreview();
    syncWorkbenchDefaults(s);
  };

  const loaded = loadWpsSettings(ctx);
  if (cfgStorageHint) cfgStorageHint.textContent = `纯本地存储 (${loaded.storageBackend}) · 零数据上传`;
  bindCfg(loaded.settings);
  applySettingsToRuntime();

  cfgTheme?.addEventListener('change', () => renderSwatches(cfgTheme.value));
  cfgFileTemplate?.addEventListener('input', updatePreview);

  document.getElementById('btnCfgSave')?.addEventListener('click', () => {
    const dpiNum = Number(cfgExportDpi?.value ?? 300);
    const capNum = Number(cfgRollbackCap?.value ?? 20);
    const updated: WpsInkCraftSettings = {
      schemaVersion: 1,
      defaultThemeId: cfgTheme?.value || 'fluent_modern',
      defaultCanvasPreset: cfgCanvasPreset?.value || 'standard_report',
      defaultFontFamily: cfgFontFamily?.value || 'Microsoft YaHei UI',
      autoApplyPolishOnCreate: Boolean(cfgAutoPolish?.checked),
      showDataLabelsByDefault: Boolean(cfgShowLabels?.checked),
      defaultAuxMode: cfgAuxMode?.value === 'dedicatedSheet' ? 'dedicatedSheet' : 'sameSheetRight',
      hideDedicatedAuxSheet: Boolean(cfgHideAux?.checked),
      includeHiddenRows: Boolean(cfgIncludeHidden?.checked),
      styleRollbackCapacity: capNum === 5 || capNum === 10 ? capNum : 20,
      defaultExportDpi: dpiNum === 150 || dpiNum === 600 ? dpiNum : 300,
      defaultExportFormat: 'png',
      exportFileNameTemplate: (cfgFileTemplate?.value ?? '').trim() || 'InkCraft_{ChartType}_{Date}',
      successFeedbackMode: cfgFeedbackMode?.value === 'dialog' ? 'dialog' : 'toast',
      autoOpenTaskPaneOnCreate: Boolean(cfgAutoOpenPane?.checked),
      logLevel: cfgLogLevel?.value === 'Error' || cfgLogLevel?.value === 'Info' ? cfgLogLevel.value : 'Warn'
    };
    saveWpsSettings(updated, ctx);
    syncWorkbenchDefaults(updated);
    applySettingsToRuntime();
    showInPaneToast('墨语 · 插件设置', '偏好设置已保存并立即生效。');
  });

  const resetBar = document.getElementById('cfgResetConfirm');
  document.getElementById('btnCfgReset')?.addEventListener('click', () => resetBar?.classList.remove('hidden'));
  document.getElementById('btnCfgResetCancel')?.addEventListener('click', () => resetBar?.classList.add('hidden'));
  document.getElementById('btnCfgResetOk')?.addEventListener('click', () => {
    saveWpsSettings({ ...DEFAULT_WPS_SETTINGS }, ctx);
    bindCfg({ ...DEFAULT_WPS_SETTINGS });
    applySettingsToRuntime();
    resetBar?.classList.add('hidden');
    showInPaneToast('墨语 · 插件设置', '已恢复全部出厂默认设置。');
  });

  const copyWithToast = (text: string, msg: string) => {
    try {
      if (navigator.clipboard?.writeText) void navigator.clipboard.writeText(text);
    } catch { /* ignore */ }
    showInPaneToast('已复制到剪贴板', msg);
  };

  document.getElementById('btnCfgCopyDiag')?.addEventListener('click', () =>
    copyWithToast(buildDiagnosticsText(), '脱敏环境诊断信息已复制。')
  );
  document.getElementById('btnAboutCopyEmail')?.addEventListener('click', () =>
    copyWithToast('ypj127@163.com', '已复制联系邮箱 ypj127@163.com')
  );
  document.getElementById('btnAboutCopyRepo')?.addEventListener('click', () =>
    copyWithToast('https://github.com/Andyang127/InkCraft-for-Excel', '已复制 GitHub 仓库地址')
  );
  document.getElementById('btnAboutCopyDiag')?.addEventListener('click', () =>
    copyWithToast(buildDiagnosticsText(), '脱敏环境诊断信息已复制。')
  );

  const aboutDiagPre = document.getElementById('aboutDiagPre');
  if (aboutDiagPre) aboutDiagPre.textContent = buildDiagnosticsText();
}

window.addEventListener('DOMContentLoaded', () => {
  document.querySelectorAll<HTMLButtonElement>('.pivot-bar button').forEach((btn) => {
    btn.addEventListener('click', () => {
      const tab = btn.dataset.tab as WpsTaskPaneTab | undefined;
      if (tab) switchTab(tab);
    });
  });

  document.getElementById('toastBanner')?.addEventListener('click', (e) => {
    (e.currentTarget as HTMLElement).classList.add('hidden');
  });

  initInlineSettingsAndAbout();

  document.getElementById('btnCreateChart')?.addEventListener('click', () =>
    withWriteLock(() => {
      const app = getWpsApp();
      const wb = app?.ActiveWorkbook;
      const ws = app?.ActiveSheet;
      const sel = app?.Selection;
      if (!wb || !ws || !sel) {
        setFeedback('[IC-E001] 未检测到活动工作簿或选区。', true);
        return;
      }
      const settings = applySettingsToRuntime();
      const auxMode = ((document.getElementById('selAuxMode') as HTMLSelectElement)?.value as any) ?? settings.defaultAuxMode;
      const req: CreateChartRequest = {
        chartType: ((document.getElementById('selChartType') as HTMLSelectElement)?.value as any) ?? 'bar_reverse',
        themeId: (document.getElementById('selThemeCreate') as HTMLSelectElement)?.value ?? settings.defaultThemeId,
        canvasPreset: (document.getElementById('selPresetCreate') as HTMLSelectElement)?.value ?? settings.defaultCanvasPreset,
        auxMode,
        includeHiddenRows: settings.includeHiddenRows,
        confirmPerformanceLimit: (prompt) =>
          showWpsConfirmDialog('墨语 · 性能安全红线提醒', '选区规模超过推荐性能红线', prompt, '仍要继续', '取消生成', false)
      };
      const res = createWpsChartFromSelection(wb, ws, sel, req);
      if (res.success && settings.hideDedicatedAuxSheet && auxMode === 'dedicatedSheet') {
        tryHideWpsAuxSheet(wb);
      }
      setFeedback(res.success ? res.message : `[${res.errorCode}] ${res.message}`, !res.success);
      if (res.success) showInPaneToast('墨语 · 建图完成', res.message);
      syncPassive(true);
    })
  );

  document.getElementById('btnCheckDirty')?.addEventListener('click', () =>
    withWriteLock(() => {
      const app = getWpsApp();
      const wb = app?.ActiveWorkbook;
      const co = getEmbeddedChartObject(app);
      if (!wb || !co) {
        setFeedback('[IC-E005] 请先选中工作表中的嵌入式墨语图表（暂不支持独立图表工作表）。', true);
        return;
      }
      const chk = checkWpsChartDirty(wb, co);
      const banner = document.getElementById('dirtyBanner');
      if (banner) {
        banner.textContent = chk.summary;
        banner.className = chk.isDirty ? 'banner' : 'banner ok';
      }
    })
  );

  document.getElementById('btnRefreshChart')?.addEventListener('click', () =>
    withWriteLock(() => {
      const app = getWpsApp();
      const wb = app?.ActiveWorkbook;
      const co = getEmbeddedChartObject(app);
      if (!wb || !co) {
        setFeedback('[IC-E005] 请先选中工作表中的嵌入式墨语图表。', true);
        return;
      }
      applySettingsToRuntime();
      const res = refreshWpsChart(wb, co);
      setFeedback(res.success ? res.message : `[${res.errorCode}] ${res.message}`, !res.success);
      const banner = document.getElementById('dirtyBanner');
      if (banner && res.success) {
        banner.textContent = '源数据已同步最新';
        banner.className = 'banner ok';
        showInPaneToast('墨语 · 无损刷新', res.message);
      }
      syncPassive(true);
    })
  );

  document.getElementById('btnApplyTheme')?.addEventListener('click', () =>
    withWriteLock(() => {
      const app = getWpsApp();
      const co = getEmbeddedChartObject(app);
      const meta = co ? extractWpsMetadata(String(co?.ShapeRange?.AlternativeText ?? '')) : null;
      if (!co || !meta) {
        setFeedback('[IC-E005] 请先选中嵌入式墨语图表。', true);
        return;
      }
      applySettingsToRuntime();
      const { key } = captureAndRestoreWpsStyle.buildKey(app.ActiveWorkbook, app.ActiveSheet, co);
      captureAndRestoreWpsStyle.capture(globalWpsStyleSnapshotStore, key, co, app.ActiveSheet);
      const themeId = (document.getElementById('selThemeEdit') as HTMLSelectElement)?.value ?? 'fluent_modern';
      const preset = (document.getElementById('selPresetEdit') as HTMLSelectElement)?.value ?? 'standard_report';
      restyleWpsChart(co, meta, themeId, preset);
      attachWpsChartMetadata(co, { ...meta, themeId, canvasPreset: preset });
      const msg = `已应用主题「${themeId}」与尺寸「${preset}」（辅助系列已保护）。`;
      setFeedback(msg);
      showInPaneToast('墨语 · 主题与尺寸', msg);
      syncPassive(true);
    })
  );

  document.getElementById('btnPolishNative')?.addEventListener('click', () =>
    withWriteLock(() => {
      const app = getWpsApp();
      const co = getEmbeddedChartObject(app);
      if (!co) {
        setFeedback('[IC-E005] 请先选中工作表中的嵌入式图表（暂不支持独立图表工作表）。', true);
        return;
      }
      applySettingsToRuntime();
      const { key } = captureAndRestoreWpsStyle.buildKey(app.ActiveWorkbook, app.ActiveSheet, co);
      captureAndRestoreWpsStyle.capture(globalWpsStyleSnapshotStore, key, co, app.ActiveSheet);
      const themeId = (document.getElementById('selThemeNative') as HTMLSelectElement)?.value ?? 'fluent_modern';
      applyWpsOneClickPolish(co, themeId);
      const msg = '已完成原生图表 6 项出版级精修（已保存撤销快照）。';
      setFeedback(msg);
      showInPaneToast('墨语 · 样式提纯', msg);
      syncPassive(true);
    })
  );

  const handleDirectLabel = () =>
    withWriteLock(() => {
      const app = getWpsApp();
      const co = getEmbeddedChartObject(app);
      if (!co) {
        setFeedback('[IC-E005] 请先选中工作表中的嵌入式图表。', true);
        return;
      }
      const { key } = captureAndRestoreWpsStyle.buildKey(app.ActiveWorkbook, app.ActiveSheet, co);
      captureAndRestoreWpsStyle.capture(globalWpsStyleSnapshotStore, key, co, app.ActiveSheet);
      const res = applyWpsDirectLabels(co);
      setFeedback(res.success ? res.message : `[${res.errorCode}] ${res.message}`, !res.success);
      if (res.success) showInPaneToast('墨语 · 直接标注', res.message);
      syncPassive(true);
    });
  document.getElementById('btnDirectLabelIc')?.addEventListener('click', handleDirectLabel);
  document.getElementById('btnDirectLabelNative')?.addEventListener('click', handleDirectLabel);

  const handleQuickExport = () =>
    withWriteLock(() => {
      const app = getWpsApp();
      const co = getEmbeddedChartObject(app);
      if (!co) {
        setFeedback('[IC-E005] 请先选中工作表中的嵌入式图表。', true);
        return;
      }
      const { settings } = loadWpsSettings(getSettingsContext());
      const meta = extractWpsMetadata(String(co.ShapeRange?.AlternativeText ?? ''));
      const fileName = formatWpsExportFileName(settings.exportFileNameTemplate, meta?.chartType || 'Chart', 'png');
      openWpsExportDialog(`C:\\Users\\Public\\${fileName}`);
    });
  document.getElementById('btnQuickExportIc')?.addEventListener('click', handleQuickExport);
  document.getElementById('btnQuickExportNative')?.addEventListener('click', handleQuickExport);

  const deleteBar = document.getElementById('deleteManagedConfirm');
  document.getElementById('btnDeleteManaged')?.addEventListener('click', () => deleteBar?.classList.remove('hidden'));
  document.getElementById('btnDeleteManagedCancel')?.addEventListener('click', () => deleteBar?.classList.add('hidden'));
  document.getElementById('btnDeleteManagedOk')?.addEventListener('click', () =>
    withWriteLock(() => {
      deleteBar?.classList.add('hidden');
      const app = getWpsApp();
      const wb = app?.ActiveWorkbook;
      const ws = app?.ActiveSheet;
      const co = getEmbeddedChartObject(app);
      if (!wb || !ws || !co) {
        setFeedback('[IC-E005] 请先选中嵌入式墨语图表。', true);
        return;
      }
      const res = deleteWpsManagedObjectOrGroup(wb, ws, co);
      setFeedback(res.success ? res.message : `[${res.errorCode}] ${res.message}`, !res.success);
      if (res.success) showInPaneToast('墨语 · 安全删除', res.message);
      syncPassive(true);
    })
  );

  const clearRangeBar = document.getElementById('clearRangeConfirm');
  document.getElementById('btnClearRangeVisual')?.addEventListener('click', () => clearRangeBar?.classList.remove('hidden'));
  document.getElementById('btnClearRangeCancel')?.addEventListener('click', () => clearRangeBar?.classList.add('hidden'));
  document.getElementById('btnClearRangeOk')?.addEventListener('click', () =>
    withWriteLock(() => {
      clearRangeBar?.classList.add('hidden');
      const app = getWpsApp();
      const wb = app?.ActiveWorkbook;
      const sel = document.getElementById('selRangeVisual') as HTMLSelectElement | null;
      const rangeName = sel?.value ?? '';
      if (!wb || !rangeName) {
        setFeedback('[IC-E005] 未选择可清除的受控区域微图。', true);
        return;
      }
      const res = clearWpsRangeVisual(wb, rangeName);
      setFeedback(res.success ? res.message : `[${res.errorCode}] ${res.message}`, !res.success);
      if (res.success) showInPaneToast('墨语 · 整区清除', res.message);
      syncPassive(true);
    })
  );

  window.addEventListener('storage', () => pollExternalSignals());
  syncPassive(true);
  window.setInterval(() => syncPassive(false), 300);
});
