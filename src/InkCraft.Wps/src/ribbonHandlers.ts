import ribbonConfig from '../../../shared/rules/ribbon-config.json';
import { isRibbonControlVisible } from './ribbonVisibility';
import { readSelectionBatched, type WpsAppLike } from './wpsBatchAdapter';

declare global {
  interface Window {
    wps?: {
      EtApplication?: () => WpsAppLike & { Version?: string };
      CreateTaskPane?: (url: string, title?: string) => { Visible: boolean; DockPosition?: number; Width?: number };
      PluginStorage?: { getItem: (k: string) => string; setItem: (k: string, v: string) => void };
      ribbonUI?: unknown;
    };
    OnAddinLoad?: (ribbonUI: unknown) => boolean;
    GetVisible?: (control: { Id?: string; id?: string }) => boolean;
    OnToggleTaskPane?: () => void;
    OnInspectSelection?: () => void;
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

window.OnAbout = (): void => {
  const version = window.wps?.EtApplication?.()?.Version ?? 'unknown';
  alert(
    `墨语 · InkCraft  v0.1.0-poc1\n` +
      `Excel / WPS 专业图表增强插件\n` +
      `隐私承诺：纯本地离线运行 · 零联网请求 · 零数据上传\n` +
      `By：【浅醉·墨语】Andy_127 | MIT License\n` +
      `Host: WPS 表格 ${version}`
  );
};
