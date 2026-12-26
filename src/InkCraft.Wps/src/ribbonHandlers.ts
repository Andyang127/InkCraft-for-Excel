import ribbonConfig from '../../../shared/rules/ribbon-config.json';
import { formatWpsExportFileName, loadWpsSettings } from './config/wpsSettingsStore';
import { getControlCopy } from './copy/terminologyRegistry';
import {
  applyWpsNaBreakMirror,
  bindWpsTable,
  createWpsControlLinkedChart,
  createWpsDynamicNames
} from './dynamic/wpsDynamicInteractionService';
import { applyWpsOneClickPolish } from './engine/wpsChartAudit';
import {
  createWpsChartFromSelection,
  deleteWpsManagedObjectOrGroup,
  refreshWpsChart,
  type CreateChartRequest,
  type SupportedChartType
} from './engine/wpsChartRefreshEngine';
import {
  reverseWpsBarCategories,
  syncWpsSecondaryAxisColor,
  zeroWpsYAxis
} from './native/wpsNativeEnhancementService';
import { attachWpsChartMetadata, extractWpsMetadata, type WpsWorkbookLike } from './poc2/wpsAuxWriter';
import { resolveWpsControlImage } from './ribbonIcons';
import { isRibbonControlVisible } from './ribbonVisibility';
import { hasInteractiveChartParams } from './schemas/chartSchemaCatalog';
import { applyWpsRenderPreferences, restyleWpsChart } from './styling/wpsChartThemeStyler';
import { captureAndRestoreWpsStyle, globalWpsStyleSnapshotStore } from './styling/wpsStyleRollbackManager';
import { applyWpsUnitScaleToGroup, createWpsWanScaledChartCopy } from './styling/wpsUnitScaleService';
import {
  openWpsChartParamsDialog,
  openWpsExportDialog,
  publishWpsToastNotice,
  requestWpsTaskPaneTab,
  showWpsChoiceCardsDialog,
  showWpsConfirmDialog,
  showWpsMessageDialog,
  type WpsTaskPaneTab
} from './ui/wpsDialogBridge';
import type { WpsAppLike } from './wpsBatchAdapter';

const THEME_CYCLE = ['fluent_modern', 'editorial_slate', 'academic_okabe'];
let themeCycleIdx = 0;

declare global {
  interface Window {
    wps?: {
      EtApplication?: () => WpsAppLike & {
        Version?: string;
        ActiveWorkbook?: WpsWorkbookLike | null;
        ActiveSheet?: any;
        ActiveChart?: any;
        Selection?: any;
        Workbooks?: { Add: () => WpsWorkbookLike };
        ScreenUpdating?: boolean;
      };
      CreateTaskPane?: (url: string, title?: string) => { Visible: boolean; DockPosition?: number; Width?: number };
      ShowDialog?: (url: string, title: string, width: number, height: number, showTaskBar?: boolean) => void;
      PluginStorage?: { getItem: (k: string) => string; setItem: (k: string, v: string) => void };
      FileSystem?: { Exists: (p: string) => boolean; ReadFile: (p: string) => string; WriteFile: (p: string, c: string) => void };
      ribbonUI?: unknown;
    };
    OnAddinLoad?: (ribbonUI: unknown) => boolean;
    GetVisible?: (control: { Id?: string; id?: string }) => boolean;
    GetImage?: (control: { Id?: string; id?: string }) => string;
    GetScreenTip?: (control: { Id?: string; id?: string }) => string;
    GetSuperTip?: (control: { Id?: string; id?: string }) => string;
    OnToggleTaskPane?: () => void;
    OnZeroYAxis?: () => void;
    OnBarReverse?: () => void;
    OnTrendOrErrorBar?: () => void;
    OnSecondaryAxisColor?: () => void;
    OnCreatePareto?: () => void;
    OnCreateSpc?: () => void;
    OnCreateHistogram?: () => void;
    OnCreateBoxplot?: () => void;
    OnCreateGantt?: () => void;
    OnCreateDumbbell?: () => void;
    OnCreateTornado?: () => void;
    OnCreateQuadrant?: () => void;
    OnCreateLollipop?: () => void;
    OnCreateSlope?: () => void;
    OnCreateStep?: () => void;
    OnCreateBullet?: () => void;
    OnCreateGauge?: () => void;
    OnCreateMekko?: () => void;
    OnCreateWaffle?: () => void;
    OnCreateRose?: () => void;
    OnCreatePanel?: () => void;
    OnDenoise?: () => void;
    OnCycleTheme?: () => void;
    OnUnitScale?: () => void;
    OnRestoreStyle?: () => void;
    OnBindTable?: () => void;
    OnDynamicName?: () => void;
    OnControlLink?: () => void;
    OnNaBreak?: () => void;
    OnExportImage?: () => void;
    OnOpenWizard?: () => void;
    OnSettings?: () => void;
    OnAbout?: () => void;
  }
}

let taskPaneInstance: { Visible: boolean; Width?: number } | null = null;
let actionBusy = false;

function getPluginBaseUrl(): string {
  const href = window.location.href;
  return href.substring(0, href.lastIndexOf('/') + 1);
}

function getEmbeddedChart(app: any): any | null {
  try {
    const parent = app?.ActiveChart?.Parent;
    if (!parent || !parent.ShapeRange) return null;
    return parent;
  } catch {
    return null;
  }
}

function getWpsSettingsContext() {
  let settingsPath = '';
  try {
    const env = (window.wps as any)?.Env;
    const localAppData = typeof env?.GetAppDataPath === 'function' ? String(env.GetAppDataPath()) : '';
    if (localAppData) settingsPath = `${localAppData}\\InkCraft\\settings.json`;
  } catch { /* fallback to localStorage */ }
  return { settingsPath };
}

function getWpsApp(): any {
  try {
    return window.wps?.EtApplication?.() ?? (window as any).Application ?? null;
  } catch {
    return (window as any).Application ?? null;
  }
}

function runGuarded(title: string, fn: (app: any) => void): void {
  if (actionBusy) {
    showWpsMessageDialog(`墨语 · ${title}`, '当前操作正在执行中，请稍候完成后再试。', 'warning');
    return;
  }
  const app = getWpsApp();
  if (!app) {
    showWpsMessageDialog(`墨语 · ${title}`, '[IC-E009] 无法获取 WPS EtApplication 实例。', 'error');
    return;
  }
  actionBusy = true;
  let prevUpdating: boolean | undefined;
  try { prevUpdating = app.ScreenUpdating; } catch { /* ignore */ }
  let caughtErr: unknown = null;
  try {
    fn(app);
  } catch (err) {
    caughtErr = err;
  } finally {
    actionBusy = false;
    try {
      if (prevUpdating !== undefined) app.ScreenUpdating = prevUpdating;
    } catch { /* ignore */ }
  }
  if (caughtErr !== null) {
    showWpsMessageDialog(
      `墨语 · ${title}`,
      `执行失败：${caughtErr instanceof Error ? caughtErr.message : String(caughtErr)}`,
      'error'
    );
  }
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

function applyWpsSettingsToRuntime() {
  const { settings } = loadWpsSettings(getWpsSettingsContext());
  applyWpsRenderPreferences({
    fontFamily: settings.defaultFontFamily,
    autoPolish: settings.autoApplyPolishOnCreate,
    showDataLabels: settings.showDataLabelsByDefault
  });
  globalWpsStyleSnapshotStore.setCapacity(settings.styleRollbackCapacity);
  return settings;
}

function showWpsSuccessFeedback(title: string, message: string, feedbackMode: 'toast' | 'dialog', warnings?: string[]): void {
  const hasWarnings = Boolean(warnings && warnings.length > 0);
  // In 'toast' mode, publish to frameless docked TaskPane ONLY when TaskPane is visible;
  // if TaskPane is closed, never swallow feedback silently — show a crisp WinUI 3 confirmation dialog.
  if (feedbackMode === 'toast' && !hasWarnings && Boolean(taskPaneInstance?.Visible)) {
    publishWpsToastNotice(title, message);
  } else {
    showWpsMessageDialog(title, message, 'success', warnings);
  }
}

function showWpsActionFeedback(
  title: string,
  res: { success: boolean; errorCode?: string; message: string; warnings?: string[] },
  feedbackMode: 'toast' | 'dialog'
): void {
  if (!res.success) {
    showWpsMessageDialog(title, `[${res.errorCode ?? 'IC-E000'}] ${res.message}`, 'warning', res.warnings);
    return;
  }
  showWpsSuccessFeedback(title, res.message, feedbackMode, res.warnings);
}

function ensureWpsTaskPaneVisible(tab?: WpsTaskPaneTab): boolean {
  if (!window.wps || typeof window.wps.CreateTaskPane !== 'function') return false;
  if (tab) requestWpsTaskPaneTab(tab);
  if (taskPaneInstance) {
    try {
      taskPaneInstance.Visible = true;
      return true;
    } catch {
      taskPaneInstance = null;
    }
  }
  taskPaneInstance = window.wps.CreateTaskPane(`${getPluginBaseUrl()}taskpane.html`, '墨语工作台');
  taskPaneInstance.Width = 370;
  taskPaneInstance.Visible = true;
  return true;
}

function createM1Chart(chartType: SupportedChartType, label: string): void {
  runGuarded(label, (app) => {
    const wb = app.ActiveWorkbook;
    const ws = app.ActiveSheet;
    const sel = app.Selection;
    if (!wb || !ws || !sel) {
      showWpsMessageDialog(`墨语 · ${label}`, '[IC-E001] 请先打开工作簿并选中有效数据区域。', 'warning');
      return;
    }
    const settings = applyWpsSettingsToRuntime();
    const activeCo = getEmbeddedChart(app);
    const activeMeta = activeCo ? extractWpsMetadata(String(activeCo?.ShapeRange?.AlternativeText ?? '')) : null;
    const isSameManaged = Boolean(activeMeta && activeMeta.chartType.toLowerCase() === chartType.toLowerCase());

    const req: CreateChartRequest = {
      chartType,
      themeId: settings.defaultThemeId,
      canvasPreset: settings.defaultCanvasPreset,
      auxMode: settings.defaultAuxMode,
      includeHiddenRows: settings.includeHiddenRows,
      confirmPerformanceLimit: (prompt) =>
        showWpsConfirmDialog('墨语 · 性能安全红线提醒', '选区规模超过推荐性能红线', prompt, '仍要继续', '取消生成', false)
    };

    if (isSameManaged || hasInteractiveChartParams(chartType)) {
      const dlgRes = openWpsChartParamsDialog(
        {
          chartType,
          defaultAuxMode: settings.defaultAuxMode,
          defaultIncludeHiddenRows: settings.includeHiddenRows,
          hasExistingManaged: isSameManaged,
          existingGroupId: activeMeta?.groupId ?? undefined
        },
        label
      );
      if (!dlgRes || dlgRes.action === 'cancel') return;
      if (dlgRes.action === 'delete' && activeCo) {
        const delRes = deleteWpsManagedObjectOrGroup(wb, ws, activeCo);
        showWpsActionFeedback('墨语 · 安全删除', delRes, settings.successFeedbackMode);
        return;
      }
      if (dlgRes.action === 'reedit' && activeCo) {
        const reRes = refreshWpsChart(wb, activeCo);
        showWpsActionFeedback('墨语 · 无损刷新重绘', reRes, settings.successFeedbackMode);
        return;
      }
      req.auxMode = dlgRes.auxMode;
      req.includeHiddenRows = dlgRes.includeHiddenRows;
      const p = dlgRes.params ?? {};
      if (p.spcMode) req.spcMode = String(p.spcMode).toLowerCase() === 'sigma3' ? 'ThreeSigma' : 'IMR';
      if (typeof p.includeMrChart === 'boolean') req.includeMrChart = p.includeMrChart;
      if (typeof p.clampLclZero === 'boolean') req.clampLclToZero = p.clampLclZero;
      if (p.binMode) req.histBinMode = String(p.binMode) as any;
      if (Number(p.binWidth) > 0) req.histBinWidth = Number(p.binWidth);
      if (Number(p.binCount) >= 2) req.histBinCount = Number(p.binCount);
      if (p.quartileMode) req.quartileMode = String(p.quartileMode) === 'EXC' ? 'EXC' : 'INC';
      if (p.splitMethod) req.quadrantCrosshairMode = String(p.splitMethod) === 'median' ? 'median' : 'mean';
      if (p.stepMode) req.stepMode = String(p.stepMode) === 'step-before' ? 'step-before' : 'step-after';
      if (p.scaleMode) req.roseScaleMode = String(p.scaleMode) === 'radius' ? 'radius' : 'area';
      if (Number(p.segmentCount) === 5) req.gaugeSegments = 5;
      if (p.panelSubtype) req.panelSubtype = String(p.panelSubtype) as any;
      if (Number(p.panelColumns) > 0) req.panelColumns = Number(p.panelColumns);
    }

    const res = createWpsChartFromSelection(wb, ws, sel, req);
    if (res.success && settings.hideDedicatedAuxSheet && req.auxMode === 'dedicatedSheet') {
      tryHideWpsAuxSheet(wb);
    }
    if (res.success && settings.autoOpenTaskPaneOnCreate) {
      ensureWpsTaskPaneVisible('workbench');
    }
    showWpsActionFeedback(`墨语 · ${label}`, res, settings.successFeedbackMode);
  });
}

window.OnAddinLoad = (ribbonUI: unknown): boolean => {
  if (window.wps) {
    window.wps.ribbonUI = ribbonUI;
    try {
      const apiEvent = (window.wps as any).ApiEvent;
      if (apiEvent && typeof apiEvent.AddApiEventListener === 'function') {
        apiEvent.AddApiEventListener('WorkbookBeforeClose', (wb: any) => {
          const wbId = String(wb?.FullName || wb?.Name || '').trim();
          if (wbId) globalWpsStyleSnapshotStore.removeByWorkbook(wbId);
        });
      }
    } catch { /* ignore if WPS build omits ApiEvent */ }
  }
  return true;
};

window.GetVisible = (control: { Id?: string; id?: string }): boolean =>
  isRibbonControlVisible(ribbonConfig, control?.Id ?? control?.id);

window.GetImage = (control: { Id?: string; id?: string }): string =>
  resolveWpsControlImage(control?.Id ?? control?.id);

window.GetScreenTip = (control: { Id?: string; id?: string }): string =>
  getControlCopy(control?.Id ?? control?.id ?? '')?.screenTip ?? '';

window.GetSuperTip = (control: { Id?: string; id?: string }): string =>
  getControlCopy(control?.Id ?? control?.id ?? '')?.superTip ?? '';

window.OnToggleTaskPane = (): void => {
  if (!window.wps || typeof window.wps.CreateTaskPane !== 'function') {
    showWpsMessageDialog('墨语工作台', '[IC-E009] 当前 WPS 版本不支持 CreateTaskPane。', 'error');
    return;
  }
  if (taskPaneInstance) {
    try {
      taskPaneInstance.Visible = !taskPaneInstance.Visible;
      return;
    } catch {
      taskPaneInstance = null;
    }
  }
  requestWpsTaskPaneTab('workbench');
  taskPaneInstance = window.wps.CreateTaskPane(`${getPluginBaseUrl()}taskpane.html`, '墨语工作台');
  taskPaneInstance.Width = 370;
  taskPaneInstance.Visible = true;
};

window.OnZeroYAxis = () =>
  runGuarded('纵轴归零', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      showWpsMessageDialog('墨语 · 纵轴归零', '[IC-E005] 请先选中工作表中的嵌入式图表。', 'warning');
      return;
    }
    const settings = applyWpsSettingsToRuntime();
    const res = zeroWpsYAxis(app.ActiveWorkbook, app.ActiveSheet, co, () =>
      showWpsConfirmDialog(
        '墨语 · 纵轴归零',
        '检测到当前数据全部为负值',
        '是否将纵轴上限归零（MaximumScale = 0）以符合负值图表基线规范？',
        '将上限归零',
        '保持不变'
      )
    );
    showWpsActionFeedback('墨语 · 纵轴归零', res, settings.successFeedbackMode);
  });

window.OnBarReverse = () =>
  runGuarded('条形逆序', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      showWpsMessageDialog('墨语 · 条形逆序', '[IC-E005] 请先选中工作表中的 2D 条形图。', 'warning');
      return;
    }
    const settings = applyWpsSettingsToRuntime();
    const res = reverseWpsBarCategories(app.ActiveWorkbook, app.ActiveSheet, co);
    showWpsActionFeedback('墨语 · 条形逆序', res, settings.successFeedbackMode);
  });

window.OnTrendOrErrorBar = () => {
  const app = getWpsApp();
  if (!app || !getEmbeddedChart(app)) {
    showWpsMessageDialog('墨语 · 趋势误差', '[IC-E005] 请先选中工作表中的嵌入式图表。', 'warning');
    return;
  }
  const url = `${getPluginBaseUrl()}trend-error.html`;
  if (typeof window.wps?.ShowDialog === 'function') {
    window.wps.ShowDialog(url, '墨语 · 趋势线与误差线', 460, 410, true);
    return;
  }
  showWpsMessageDialog('墨语 · 趋势误差', '[IC-E009] 当前 WPS 环境不支持交互对话框接口。', 'warning');
};

window.OnSecondaryAxisColor = () =>
  runGuarded('次轴同色', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      showWpsMessageDialog('墨语 · 次轴同色', '[IC-E005] 请先选中包含次坐标轴的嵌入式图表。', 'warning');
      return;
    }
    const settings = applyWpsSettingsToRuntime();
    const res = syncWpsSecondaryAxisColor(app.ActiveWorkbook, app.ActiveSheet, co);
    showWpsActionFeedback('墨语 · 次轴同色', res, settings.successFeedbackMode);
  });

window.OnCreatePareto = () => createM1Chart('pareto', '排列图');
window.OnCreateSpc = () => createM1Chart('spc', '控制图 (SPC)');
window.OnCreateHistogram = () => createM1Chart('histogram', '直方图');
window.OnCreateBoxplot = () => createM1Chart('boxplot', '箱线图');
window.OnCreateGantt = () => createM1Chart('gantt', '甘特图');
window.OnCreateDumbbell = () => createM1Chart('dumbbell', '哑铃图');
window.OnCreateTornado = () => createM1Chart('tornado', '旋风图');
window.OnCreateQuadrant = () => createM1Chart('quadrant', '四象限图');
window.OnCreateLollipop = () => createM1Chart('lollipop', '棒棒糖图');
window.OnCreateSlope = () => createM1Chart('slope', '坡度图');
window.OnCreateStep = () => createM1Chart('step', '阶梯图');
window.OnCreateBullet = () => createM1Chart('bullet', '子弹图');
window.OnCreateGauge = () => createM1Chart('gauge', '仪表盘');
window.OnCreateMekko = () => createM1Chart('mekko', '不等宽柱形图');
window.OnCreateWaffle = () => createM1Chart('waffle', '华夫饼图');
window.OnCreateRose = () => createM1Chart('rose', '南丁格尔玫瑰图');
window.OnCreatePanel = () => createM1Chart('panel', '面板图');

window.OnOpenWizard = () => {
  const url = `${getPluginBaseUrl()}wizard.html`;
  if (typeof window.wps?.ShowDialog === 'function') {
    window.wps.ShowDialog(url, '墨语 · 智能图表选型向导', 960, 620, true);
  } else {
    window.open(url, 'InkCraftWizard', 'width=960,height=620');
  }
};

function resolveWpsChartOrGroup(sheet: any, co: any): any[] {
  const meta = extractWpsMetadata(String(co?.ShapeRange?.AlternativeText ?? ''));
  if (meta?.groupId && sheet) {
    const members: any[] = [];
    try {
      const count = Number(sheet.ChartObjects?.()?.Count ?? 0);
      for (let i = 1; i <= count; i++) {
        const item = sheet.ChartObjects(i);
        const m = extractWpsMetadata(String(item?.ShapeRange?.AlternativeText ?? ''));
        if (m?.groupId && m.groupId.toLowerCase() === meta.groupId.toLowerCase()) members.push(item);
      }
    } catch { /* ignore */ }
    if (members.length > 0) return members;
  }
  return [co];
}

window.OnDenoise = () =>
  runGuarded('样式提纯', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      showWpsMessageDialog('墨语 · 样式提纯', '[IC-E005] 请先选中工作表中的嵌入式图表。', 'warning');
      return;
    }
    const meta = extractWpsMetadata(String(co.ShapeRange?.AlternativeText ?? ''));
    if (meta?.objectModel === 'RangeVisual') {
      showWpsMessageDialog('墨语 · 样式提纯', '[IC-E006] 区域微图（华夫饼图）不支持样式提纯。', 'warning');
      return;
    }
    const settings = applyWpsSettingsToRuntime();
    const { key } = captureAndRestoreWpsStyle.buildKey(app.ActiveWorkbook, app.ActiveSheet, co);
    captureAndRestoreWpsStyle.capture(globalWpsStyleSnapshotStore, key, co, app.ActiveSheet);
    for (const target of resolveWpsChartOrGroup(app.ActiveSheet, co)) {
      const targetMeta = extractWpsMetadata(String(target.ShapeRange?.AlternativeText ?? '')) ?? undefined;
      applyWpsOneClickPolish(target, settings.defaultThemeId, targetMeta);
    }
    showWpsSuccessFeedback('墨语 · 样式提纯', '已完成出版级样式提纯（已保护辅助系列并保存恢复快照）。', settings.successFeedbackMode);
  });

window.OnCycleTheme = () =>
  runGuarded('主题配色', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      showWpsMessageDialog('墨语 · 主题配色', '[IC-E005] 请先选中工作表中的嵌入式图表。', 'warning');
      return;
    }
    const rootMeta = extractWpsMetadata(String(co.ShapeRange?.AlternativeText ?? ''));
    if (rootMeta?.objectModel === 'RangeVisual') {
      showWpsMessageDialog('墨语 · 主题配色', '[IC-E006] 区域微图（华夫饼图）不支持主题配色。', 'warning');
      return;
    }
    const settings = applyWpsSettingsToRuntime();
    themeCycleIdx = (themeCycleIdx + 1) % THEME_CYCLE.length;
    const nextTheme = THEME_CYCLE[themeCycleIdx];
    const { key } = captureAndRestoreWpsStyle.buildKey(app.ActiveWorkbook, app.ActiveSheet, co);
    captureAndRestoreWpsStyle.capture(globalWpsStyleSnapshotStore, key, co, app.ActiveSheet);
    for (const target of resolveWpsChartOrGroup(app.ActiveSheet, co)) {
      const m = extractWpsMetadata(String(target.ShapeRange?.AlternativeText ?? ''));
      if (m) {
        restyleWpsChart(target, m, nextTheme);
        attachWpsChartMetadata(target, { ...m, themeId: nextTheme });
      } else {
        applyWpsOneClickPolish(target, nextTheme);
      }
    }
    showWpsSuccessFeedback('墨语 · 主题配色', `已切换配色主题「${nextTheme}」（辅助系列已保护）。`, settings.successFeedbackMode);
  });

window.OnUnitScale = () =>
  runGuarded('量级缩写', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      showWpsMessageDialog('墨语 · 量级缩写', '[IC-E005] 请先选中工作表中的嵌入式图表。', 'warning');
      return;
    }
    const picked = showWpsChoiceCardsDialog(
      '墨语 · 量级缩写',
      '选择数字格式化减负方式',
      'K / M 仅修改显示格式且支持整组图表一键撤销；中文“万”严禁使用失真纯格式，将安全复制新图并生成 /10000 缩放辅助列。',
      [
        { key: 'K', title: '千位缩写 K（0.0,"K"）', description: '适合万元以下大额指标，如 125,000 显示为 125.0K（支持整组生效）。', badge: '常用' },
        { key: 'M', title: '百万位缩写 M（0.0,,"M"）', description: '适合营收、GMV 等百万级以上大额数据。' },
        { key: 'wan', title: '中文「万」单位（复制新图 + /10000 缩放列）', description: '在 _InkCraft_Data 建立 /10000 辅助列并复制新图（单位：万），原数据零修改。', badge: '中文报告' }
      ]
    );
    if (picked !== 'K' && picked !== 'M' && picked !== 'wan') return;
    const settings = applyWpsSettingsToRuntime();
    if (picked === 'wan') {
      const res = createWpsWanScaledChartCopy(app.ActiveWorkbook, app.ActiveSheet, co, settings.defaultThemeId);
      showWpsActionFeedback('墨语 · 量级缩写', res, settings.successFeedbackMode);
      return;
    }
    const { key } = captureAndRestoreWpsStyle.buildKey(app.ActiveWorkbook, app.ActiveSheet, co);
    captureAndRestoreWpsStyle.capture(globalWpsStyleSnapshotStore, key, co, app.ActiveSheet);
    const targets = resolveWpsChartOrGroup(app.ActiveSheet, co);
    const res = applyWpsUnitScaleToGroup(targets, picked);
    showWpsActionFeedback('墨语 · 量级缩写', res, settings.successFeedbackMode);
  });

window.OnRestoreStyle = () =>
  runGuarded('撤销样式', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      showWpsMessageDialog('墨语 · 撤销样式', '[IC-E005] 请先选中工作表中的嵌入式图表。', 'warning');
      return;
    }
    const settings = applyWpsSettingsToRuntime();
    const { key } = captureAndRestoreWpsStyle.buildKey(app.ActiveWorkbook, app.ActiveSheet, co);
    const res = captureAndRestoreWpsStyle.restore(globalWpsStyleSnapshotStore, key, co, app.ActiveSheet);
    showWpsActionFeedback('墨语 · 撤销样式', res, settings.successFeedbackMode);
  });

window.OnBindTable = () =>
  runGuarded('绑定超表', (app) => {
    const wb = app.ActiveWorkbook;
    const ws = app.ActiveSheet;
    if (!wb || !ws) {
      showWpsMessageDialog('墨语 · 绑定超表', '[IC-E001] 请先打开工作簿并选中连续数据区域。', 'warning');
      return;
    }
    const settings = applyWpsSettingsToRuntime();
    const res = bindWpsTable(wb, ws, app.Selection, getEmbeddedChart(app));
    showWpsActionFeedback('墨语 · 绑定超表', res, settings.successFeedbackMode);
  });

window.OnDynamicName = () =>
  runGuarded('动态名称', (app) => {
    const wb = app.ActiveWorkbook;
    const ws = app.ActiveSheet;
    if (!wb || !ws) {
      showWpsMessageDialog('墨语 · 动态名称', '[IC-E001] 请先打开工作簿并选中包含表头的数据区域。', 'warning');
      return;
    }
    const settings = applyWpsSettingsToRuntime();
    const res = createWpsDynamicNames(wb, ws, app.Selection);
    showWpsActionFeedback('墨语 · 动态名称', res, settings.successFeedbackMode);
  });

window.OnControlLink = () =>
  runGuarded('控件联动', (app) => {
    const wb = app.ActiveWorkbook;
    const ws = app.ActiveSheet;
    if (!wb || !ws) {
      showWpsMessageDialog('墨语 · 控件联动', '[IC-E001] 请先打开工作簿并选中至少 3 列数据区域（分类 + 多个指标）。', 'warning');
      return;
    }
    const settings = applyWpsSettingsToRuntime();
    const res = createWpsControlLinkedChart(
      wb,
      ws,
      app.Selection,
      settings.defaultThemeId,
      settings.defaultCanvasPreset,
      'sameSheetRight',
      getEmbeddedChart(app)
    );
    showWpsActionFeedback('墨语 · 控件联动', res, settings.successFeedbackMode);
  });

window.OnNaBreak = () =>
  runGuarded('空值断点', (app) => {
    const wb = app.ActiveWorkbook;
    const ws = app.ActiveSheet;
    if (!wb || !ws) {
      showWpsMessageDialog('墨语 · 空值断点', '[IC-E001] 请先打开工作簿并选中数据列或二维折线/散点图。', 'warning');
      return;
    }
    const picked = showWpsChoiceCardsDialog(
      '墨语 · 空值断点',
      '选择原表错误值处理策略',
      '将在右侧留白区生成非破坏性 #N/A 镜像列（零修改原数据与公式），防止二维折线图/散点图遇空单元格骤降为零。',
      [
        { key: 'preserve', title: '保留原有公式错误值（推荐）', description: '仅将空白单元格与空字符串转为 NA()，原表 #DIV/0! 等错误保持可见。', badge: '推荐' },
        { key: 'convert', title: '空值与错误值一并转为 #N/A', description: '将空白单元格及公式错误值统一屏蔽为 NA()，保证折线图平滑连续。' }
      ]
    );
    if (!picked) return;
    const activeCo = getEmbeddedChart(app);
    const rebind = activeCo
      ? showWpsConfirmDialog(
          '墨语 · 空值断点',
          '是否同步将当前图表切换至镜像数据源？',
          '确认后将把当前二维折线/散点图的数据源切换至非破坏性 #N/A 镜像列（原表数据零修改）；取消则仅生成镜像列。',
          '同步切换图表数据源',
          '仅生成镜像列',
          false
        )
      : false;
    const settings = applyWpsSettingsToRuntime();
    const res = applyWpsNaBreakMirror(wb, ws, app.Selection, activeCo, picked === 'convert', 16, 0, rebind);
    showWpsActionFeedback('墨语 · 空值断点', res, settings.successFeedbackMode);
  });

window.OnExportImage = () =>
  runGuarded('导出图片', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      showWpsMessageDialog('墨语 · 导出图片', '[IC-E005] 请先选中工作表中的嵌入式图表。', 'warning');
      return;
    }
    const { settings } = loadWpsSettings(getWpsSettingsContext());
    const meta = extractWpsMetadata(String(co.ShapeRange?.AlternativeText ?? ''));
    const fileName = formatWpsExportFileName(settings.exportFileNameTemplate, meta?.chartType || 'Chart', 'png');
    openWpsExportDialog(`C:\\Users\\Public\\${fileName}`);
  });

window.OnSettings = () => {
  // Plan A: Open frameless docked TaskPane directly on Settings Pivot tab (zero floating OS border)
  if (ensureWpsTaskPaneVisible('settings')) return;
  const url = `${getPluginBaseUrl()}settings.html`;
  if (typeof window.wps?.ShowDialog === 'function') {
    window.wps.ShowDialog(url, '墨语 · 插件设置中心', 800, 560, true);
  } else {
    window.open(url, 'InkCraftSettings', 'width=800,height=560');
  }
};

window.OnAbout = (): void => {
  // Plan A: Open frameless docked TaskPane directly on About Pivot tab (zero floating OS border)
  if (ensureWpsTaskPaneVisible('about')) return;
  const url = `${getPluginBaseUrl()}about.html`;
  if (typeof window.wps?.ShowDialog === 'function') {
    window.wps.ShowDialog(url, '关于墨语 · InkCraft', 560, 510, true);
  } else {
    window.open(url, 'InkCraftAbout', 'width=560,height=510');
  }
};
