import { applyWpsOneClickPolish } from './engine/wpsChartAudit';
import {
  checkWpsChartDirty,
  createWpsChartFromSelection,
  refreshWpsChart,
  type CreateChartRequest
} from './engine/wpsChartRefreshEngine';
import { attachWpsChartMetadata, extractWpsMetadata } from './poc2/wpsAuxWriter';
import { normalizeThemeId } from './styling/themeRegistry';
import { restyleWpsChart } from './styling/wpsChartThemeStyler';
import { resolveTaskPaneViewState, type TaskPaneViewState } from './taskpaneState';

let lastSignature = '';
let actionLocked = false;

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

function syncPassive(force = false): void {
  const app = window.wps?.EtApplication?.();
  if (!app) return;
  const t0 = performance.now();
  const state = resolveTaskPaneViewState(app as any);
  const elapsed = Math.round(performance.now() - t0);
  if (force || state.signature !== lastSignature) {
    lastSignature = state.signature;
    renderState(state, elapsed);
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

window.addEventListener('DOMContentLoaded', () => {
  document.getElementById('btnCreateChart')?.addEventListener('click', () =>
    withWriteLock(() => {
      const app = window.wps?.EtApplication?.();
      const wb = app?.ActiveWorkbook;
      const ws = app?.ActiveSheet;
      const sel = app?.Selection;
      if (!wb || !ws || !sel) {
        setFeedback('[IC-E001] 未检测到活动工作簿或选区。', true);
        return;
      }
      const req: CreateChartRequest = {
        chartType: ((document.getElementById('selChartType') as HTMLSelectElement)?.value as any) ?? 'bar_reverse',
        themeId: (document.getElementById('selThemeCreate') as HTMLSelectElement)?.value ?? 'fluent_modern',
        canvasPreset: (document.getElementById('selPresetCreate') as HTMLSelectElement)?.value ?? 'standard_report',
        auxMode: ((document.getElementById('selAuxMode') as HTMLSelectElement)?.value as any) ?? 'dedicatedSheet'
      };
      const res = createWpsChartFromSelection(wb, ws, sel, req);
      setFeedback(res.success ? res.message : `[${res.errorCode}] ${res.message}`, !res.success);
      syncPassive(true);
    })
  );

  document.getElementById('btnCheckDirty')?.addEventListener('click', () =>
    withWriteLock(() => {
      const app = window.wps?.EtApplication?.() as any;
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
      const app = window.wps?.EtApplication?.() as any;
      const wb = app?.ActiveWorkbook;
      const co = getEmbeddedChartObject(app);
      if (!wb || !co) {
        setFeedback('[IC-E005] 请先选中工作表中的嵌入式墨语图表。', true);
        return;
      }
      const res = refreshWpsChart(wb, co);
      setFeedback(res.success ? res.message : `[${res.errorCode}] ${res.message}`, !res.success);
      const banner = document.getElementById('dirtyBanner');
      if (banner && res.success) {
        banner.textContent = '源数据已同步最新';
        banner.className = 'banner ok';
      }
      syncPassive(true);
    })
  );

  document.getElementById('btnApplyTheme')?.addEventListener('click', () =>
    withWriteLock(() => {
      const app = window.wps?.EtApplication?.() as any;
      const co = getEmbeddedChartObject(app);
      const meta = co ? extractWpsMetadata(String(co?.ShapeRange?.AlternativeText ?? '')) : null;
      if (!co || !meta) {
        setFeedback('[IC-E005] 请先选中嵌入式墨语图表。', true);
        return;
      }
      const themeId = (document.getElementById('selThemeEdit') as HTMLSelectElement)?.value ?? 'fluent_modern';
      const preset = (document.getElementById('selPresetEdit') as HTMLSelectElement)?.value ?? 'standard_report';
      restyleWpsChart(co, meta, themeId, preset);
      attachWpsChartMetadata(co, { ...meta, themeId, canvasPreset: preset });
      setFeedback(`已应用主题「${themeId}」与尺寸「${preset}」（辅助系列已保护）。`);
      syncPassive(true);
    })
  );

  document.getElementById('btnPolishNative')?.addEventListener('click', () =>
    withWriteLock(() => {
      const app = window.wps?.EtApplication?.() as any;
      const co = getEmbeddedChartObject(app);
      if (!co) {
        setFeedback('[IC-E005] 请先选中工作表中的嵌入式图表（暂不支持独立图表工作表）。', true);
        return;
      }
      const themeId = (document.getElementById('selThemeNative') as HTMLSelectElement)?.value ?? 'fluent_modern';
      applyWpsOneClickPolish(co, themeId);
      setFeedback('已完成原生图表 6 项出版级精修。');
      syncPassive(true);
    })
  );

  syncPassive(true);
  window.setInterval(() => syncPassive(false), 300);
});
