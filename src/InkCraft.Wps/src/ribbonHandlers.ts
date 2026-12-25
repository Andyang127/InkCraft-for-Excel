import ribbonConfig from '../../../shared/rules/ribbon-config.json';
import { isRibbonControlVisible } from './ribbonVisibility';
import { readSelectionBatched, type WpsAppLike } from './wpsBatchAdapter';
import type { WpsWorkbookLike } from './poc2/wpsAuxWriter';
import { buildWpsPoc2DemoSheet } from './poc2/poc2StatsBuilder';
import { buildWpsPoc3DemoSheet } from './poc2/poc3PrimitivesBuilder';
import { buildWpsPoc8DemoSheets } from './poc2/poc8DerivedBuilder';

declare global {
  interface Window {
    wps?: {
      EtApplication?: () => WpsAppLike & {
        Version?: string;
        ActiveWorkbook?: WpsWorkbookLike | null;
        Workbooks?: { Add: () => WpsWorkbookLike };
        ScreenUpdating?: boolean;
      };
      CreateTaskPane?: (url: string, title?: string) => { Visible: boolean; DockPosition?: number; Width?: number };
      PluginStorage?: { getItem: (k: string) => string; setItem: (k: string, v: string) => void };
      ribbonUI?: unknown;
    };
    OnAddinLoad?: (ribbonUI: unknown) => boolean;
    GetVisible?: (control: { Id?: string; id?: string }) => boolean;
    OnToggleTaskPane?: () => void;
    OnInspectSelection?: () => void;
    OnRunPoc2Stats?: () => void;
    OnRunPoc3Primitives?: () => void;
    OnRunPoc8Derived?: () => void;
    OnAbout?: () => void;
  }
}

let taskPaneInstance: { Visible: boolean; Width?: number } | null = null;

function getPluginBaseUrl(): string {
  const href = window.location.href;
  return href.substring(0, href.lastIndexOf('/') + 1);
}

window.OnAddinLoad = (ribbonUI: unknown): boolean => {
  if (window.wps) {
    window.wps.ribbonUI = ribbonUI;
  }
  return true;
};

window.GetVisible = (control: { Id?: string; id?: string }): boolean =>
  isRibbonControlVisible(ribbonConfig, control?.Id ?? control?.id);

window.OnToggleTaskPane = (): void => {
  const wps = window.wps;
  if (!wps || typeof wps.CreateTaskPane !== 'function') {
    alert('[IC-E009] 当前 WPS 版本不支持 CreateTaskPane。');
    return;
  }

  if (!taskPaneInstance) {
    taskPaneInstance = wps.CreateTaskPane(`${getPluginBaseUrl()}taskpane.html`, '墨语 · PoC 自检窗格');
    taskPaneInstance.Width = 320;
    taskPaneInstance.Visible = true;
  } else {
    taskPaneInstance.Visible = !taskPaneInstance.Visible;
  }
};

window.OnInspectSelection = (): void => {
  const app = window.wps?.EtApplication?.();
  if (!app) {
    alert('[IC-E009] 无法获取 WPS EtApplication 实例。');
    return;
  }

  const start = performance.now();
  const snap = readSelectionBatched(app);
  const elapsed = Math.round(performance.now() - start);
  if (snap.kind === 'Chart') {
    alert(`对象类型：Chart\n名称：${snap.chartName}\nChartType：${snap.chartType ?? '-'}\n耗时：${elapsed} ms`);
  } else if (snap.kind === 'Range') {
    alert(
      `对象类型：Range（单次 Value2 批读）\n工作表：${snap.sheetName}\n地址：${snap.address} (${snap.rows} 行 × ${snap.cols} 列)\n耗时：${elapsed} ms`
    );
  } else {
    alert('[IC-E001] 当前未选中有效数据区域或图表。');
  }
};

let pocBuilderRunning = false;

function runWpsPocBuilder(title: string, runner: (wb: WpsWorkbookLike) => string): void {
  if (pocBuilderRunning) {
    alert(`【${title}】正在执行中，请稍候完成后再操作。`);
    return;
  }
  const app = window.wps?.EtApplication?.();
  if (!app) {
    alert(`[IC-E009] 无法获取 WPS EtApplication 实例。`);
    return;
  }
  pocBuilderRunning = true;
  const prevUpdating = app.ScreenUpdating;
  try {
    app.ScreenUpdating = false;
    const wb = app.ActiveWorkbook ?? app.Workbooks?.Add();
    if (!wb) {
      alert('[IC-E001] 当前无活动工作簿且无法新建工作簿。');
      return;
    }
    const msg = runner(wb);
    alert(`【${title}】\n${msg}`);
  } catch (err) {
    const detail = err instanceof Error ? err.message : String(err);
    alert(`【${title}】执行失败：\n${detail}`);
  } finally {
    pocBuilderRunning = false;
    try {
      if (prevUpdating !== undefined) app.ScreenUpdating = prevUpdating;
    } catch {
      // ignore restore failure
    }
  }
}

window.OnRunPoc2Stats = (): void => runWpsPocBuilder('PoC-2 统计图验证', buildWpsPoc2DemoSheet);
window.OnRunPoc3Primitives = (): void => runWpsPocBuilder('PoC-3 原语与格式验证', buildWpsPoc3DemoSheet);
window.OnRunPoc8Derived = (): void => runWpsPocBuilder('PoC-8 高风险衍生图门禁', buildWpsPoc8DemoSheets);

window.OnAbout = (): void => {
  const version = window.wps?.EtApplication?.()?.Version ?? 'unknown';
  alert(
    `墨语 · InkCraft  v0.1.0-poc2\n` +
      `Excel / WPS 专业图表增强插件\n` +
      `隐私承诺：纯本地离线运行 · 零联网请求 · 零数据上传\n` +
      `By：【浅醉·墨语】Andy_127 | MIT License\n` +
      `Host: WPS 表格 ${version}`
  );
};
