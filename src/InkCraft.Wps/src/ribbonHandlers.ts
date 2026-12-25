import ribbonConfig from '../../../shared/rules/ribbon-config.json';
import { loadWpsSettings, saveWpsSettings } from './config/wpsSettingsStore';
import { applyWpsOneClickPolish } from './engine/wpsChartAudit';
import { createWpsChartFromSelection, type SupportedChartType } from './engine/wpsChartRefreshEngine';
import { exportWpsChart } from './export/wpsChartExportService';
import { attachWpsChartMetadata, extractWpsMetadata, type WpsWorkbookLike } from './poc2/wpsAuxWriter';
import { resolveWpsControlImage } from './ribbonIcons';
import { isRibbonControlVisible } from './ribbonVisibility';
import { restyleWpsChart } from './styling/wpsChartThemeStyler';
import { captureAndRestoreWpsStyle, globalWpsStyleSnapshotStore } from './styling/wpsStyleRollbackManager';
import { applyWpsUnitScale } from './styling/wpsUnitScaleService';
import type { WpsAppLike } from './wpsBatchAdapter';

const APP_VERSION = '0.1.0-m1';
const THEME_CYCLE = ['ink_blue_orange', 'academic_okabe', 'business_slate'];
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
      PluginStorage?: { getItem: (k: string) => string; setItem: (k: string, v: string) => void };
      FileSystem?: { Exists: (p: string) => boolean; ReadFile: (p: string) => string; WriteFile: (p: string, c: string) => void };
      ribbonUI?: unknown;
    };
    OnAddinLoad?: (ribbonUI: unknown) => boolean;
    GetVisible?: (control: { Id?: string; id?: string }) => boolean;
    GetImage?: (control: { Id?: string; id?: string }) => string;
    OnToggleTaskPane?: () => void;
    OnCreatePareto?: () => void;
    OnCreateSpc?: () => void;
    OnCreateHistogram?: () => void;
    OnCreateBoxplot?: () => void;
    OnCreateGantt?: () => void;
    OnCreateDumbbell?: () => void;
    OnCreateTornado?: () => void;
    OnCreateQuadrant?: () => void;
    OnCreateLollipop?: () => void;
    OnDenoise?: () => void;
    OnCycleTheme?: () => void;
    OnUnitScale?: () => void;
    OnRestoreStyle?: () => void;
    OnExportImage?: () => void;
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

function runGuarded(title: string, fn: (app: any) => void): void {
  if (actionBusy) {
    alert(`【${title}】正在执行中，请稍候完成后再操作。`);
    return;
  }
  const app = window.wps?.EtApplication?.();
  if (!app) {
    alert('[IC-E009] 无法获取 WPS EtApplication 实例。');
    return;
  }
  actionBusy = true;
  const prevUpdating = app.ScreenUpdating;
  try {
    app.ScreenUpdating = false;
    fn(app);
  } catch (err) {
    alert(`【${title}】执行失败：\n${err instanceof Error ? err.message : String(err)}`);
  } finally {
    actionBusy = false;
    try {
      if (prevUpdating !== undefined) app.ScreenUpdating = prevUpdating;
    } catch { /* ignore */ }
  }
}

function createM1Chart(chartType: SupportedChartType, label: string): void {
  runGuarded(label, (app) => {
    const wb = app.ActiveWorkbook;
    const ws = app.ActiveSheet;
    const sel = app.Selection;
    if (!wb || !ws || !sel) {
      alert('[IC-E001] 请先打开工作簿并选中有效数据区域。');
      return;
    }
    const { settings } = loadWpsSettings();
    const includeMrChart =
      chartType === 'spc'
        ? confirm('默认生成 I 图（单值控制图）。是否同时附加 MR 移动极差副图组成控制图组？')
        : false;
    const res = createWpsChartFromSelection(wb, ws, sel, {
      chartType,
      themeId: settings.defaultThemeId,
      canvasPreset: settings.defaultCanvasPreset,
      auxMode: settings.defaultAuxMode,
      includeMrChart
    });
    let msg = res.success ? res.message : `[${res.errorCode}] ${res.message}`;
    if (res.warnings && res.warnings.length > 0) msg += `\n\n警告：\n- ${res.warnings.join('\n- ')}`;
    alert(`【${label}】\n${msg}`);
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

window.OnToggleTaskPane = (): void => {
  const wps = window.wps;
  if (!wps || typeof wps.CreateTaskPane !== 'function') {
    alert('[IC-E009] 当前 WPS 版本不支持 CreateTaskPane。');
    return;
  }
  if (!taskPaneInstance) {
    taskPaneInstance = wps.CreateTaskPane(`${getPluginBaseUrl()}taskpane.html`, '墨语 · 专业图表助手');
    taskPaneInstance.Width = 330;
    taskPaneInstance.Visible = true;
  } else {
    taskPaneInstance.Visible = !taskPaneInstance.Visible;
  }
};

window.OnCreatePareto = () => createM1Chart('pareto', '排列图');
window.OnCreateSpc = () => createM1Chart('spc', '控制图 (SPC)');
window.OnCreateHistogram = () => createM1Chart('histogram', '直方图');
window.OnCreateBoxplot = () => createM1Chart('boxplot', '箱形图');
window.OnCreateGantt = () => createM1Chart('gantt', '甘特图');
window.OnCreateDumbbell = () => createM1Chart('dumbbell', '哑铃图');
window.OnCreateTornado = () => createM1Chart('tornado', '旋风图');
window.OnCreateQuadrant = () => createM1Chart('quadrant', '四象限图');
window.OnCreateLollipop = () => createM1Chart('lollipop', '棒棒糖图');

function getWpsSettingsContext() {
  let settingsPath = '';
  try {
    const env = (window.wps as any)?.Env;
    const localAppData = typeof env?.GetAppDataPath === 'function' ? String(env.GetAppDataPath()) : '';
    if (localAppData) settingsPath = `${localAppData}\\InkCraft\\settings.json`;
  } catch { /* fallback to localStorage */ }
  return { settingsPath };
}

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
  runGuarded('一键去噪', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      alert('[IC-E005] 请先选中工作表中的嵌入式图表。');
      return;
    }
    const meta = extractWpsMetadata(String(co.ShapeRange?.AlternativeText ?? ''));
    if (meta?.objectModel === 'RangeVisual') {
      alert('[IC-E006] 区域微图（华夫饼）不支持一键去噪。');
      return;
    }
    const { key } = captureAndRestoreWpsStyle.buildKey(app.ActiveWorkbook, app.ActiveSheet, co);
    captureAndRestoreWpsStyle.capture(globalWpsStyleSnapshotStore, key, co, app.ActiveSheet);
    const { settings } = loadWpsSettings(getWpsSettingsContext());
    for (const target of resolveWpsChartOrGroup(app.ActiveSheet, co)) {
      const targetMeta = extractWpsMetadata(String(target.ShapeRange?.AlternativeText ?? '')) ?? undefined;
      applyWpsOneClickPolish(target, settings.defaultThemeId, targetMeta);
    }
    alert('已完成出版级一键去噪（已保护辅助系列并保存恢复快照）。');
  });

window.OnCycleTheme = () =>
  runGuarded('主题配色', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      alert('[IC-E005] 请先选中工作表中的嵌入式图表。');
      return;
    }
    const rootMeta = extractWpsMetadata(String(co.ShapeRange?.AlternativeText ?? ''));
    if (rootMeta?.objectModel === 'RangeVisual') {
      alert('[IC-E006] 区域微图（华夫饼）不支持主题配色。');
      return;
    }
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
    alert(`已切换色盲友好主题「${nextTheme}」（辅助系列已保护）。`);
  });

window.OnUnitScale = () =>
  runGuarded('单位减负', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      alert('[IC-E005] 请先选中工作表中的嵌入式图表。');
      return;
    }
    // Important #4: Cancelable prompt so clicking Cancel NEVER mutates the chart!
    const raw = prompt('请输入无损单位减负格式（输入 K 表示千位，输入 M 表示百万位；点击取消不做修改）：', 'K');
    if (raw === null || !raw.trim()) return;
    const unit = raw.trim().toUpperCase();
    if (unit !== 'K' && unit !== 'M') {
      alert('[IC-E006] 仅支持无损格式 K 或 M，未修改原图。');
      return;
    }
    const { key } = captureAndRestoreWpsStyle.buildKey(app.ActiveWorkbook, app.ActiveSheet, co);
    captureAndRestoreWpsStyle.capture(globalWpsStyleSnapshotStore, key, co, app.ActiveSheet);
    const res = applyWpsUnitScale(co, unit);
    alert(res.success ? res.message : `[${res.errorCode}] ${res.message}`);
  });

window.OnRestoreStyle = () =>
  runGuarded('恢复样式', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      alert('[IC-E005] 请先选中工作表中的嵌入式图表。');
      return;
    }
    const { key } = captureAndRestoreWpsStyle.buildKey(app.ActiveWorkbook, app.ActiveSheet, co);
    const res = captureAndRestoreWpsStyle.restore(globalWpsStyleSnapshotStore, key, co, app.ActiveSheet);
    alert(res.success ? res.message : `[${res.errorCode}] ${res.message}`);
  });

window.OnExportImage = () =>
  runGuarded('导出图片', (app) => {
    const co = getEmbeddedChart(app);
    if (!co) {
      alert('[IC-E005] 请先选中工作表中的嵌入式图表。');
      return;
    }
    const outPath = prompt('请输入 PNG 导出完整路径（WPS 原生上限 96 DPI）：', `C:\\Users\\Public\\InkCraft_Chart.png`);
    if (!outPath) return;
    const res = exportWpsChart(co, { outputPath: outPath, format: 'PNG' });
    alert(`${res.success ? res.message : `[${res.errorCode}] ${res.message}`}\n\n${res.dpiDisclaimer}`);
  });

window.OnSettings = () => {
  const { settings, storageBackend } = loadWpsSettings();
  const nextAux = confirm(
    `当前设置（存储后端：${storageBackend}）：\n` +
      `• 默认辅助区：${settings.defaultAuxMode}\n` +
      `• 默认主题：${settings.defaultThemeId}\n\n` +
      `点击「确定」切换默认辅助区模式（sameSheetRight ↔ dedicatedSheet），「取消」保持不变。`
  )
    ? settings.defaultAuxMode === 'sameSheetRight'
      ? 'dedicatedSheet'
      : 'sameSheetRight'
    : settings.defaultAuxMode;
  if (nextAux !== settings.defaultAuxMode) {
    saveWpsSettings({ ...settings, defaultAuxMode: nextAux });
    alert(`已保存默认辅助区模式为：${nextAux}`);
  }
};

window.OnAbout = (): void => {
  const version = window.wps?.EtApplication?.()?.Version ?? 'unknown';
  const { storageBackend } = loadWpsSettings();
  alert(
    `墨语 · InkCraft  v${APP_VERSION}\n` +
      `Excel / WPS 专业图表增强插件\n` +
      `核心功能：统计与高阶衍生图表、出版级美化、零遮挡排版、高清矢量导出\n` +
      `隐私承诺：纯本地离线运行 · 零联网请求 · 零数据上传\n` +
      `By：【浅醉·墨语】Andy_127 | MIT License\n` +
      `Email：ypj127@163.com | GitHub：https://github.com/Andyang127/\n` +
      `Host: WPS 表格 ${version} | SettingsStore: ${storageBackend}`
  );
};
