import { applyWpsTrendlineOrErrorBar } from './native/wpsNativeEnhancementService';
import type { ErrorBarKind, TrendlineKind } from './native/nativeEnhancementRules';

const STACKED_2D_TYPES = new Set([52, 53, 58, 59, 63, 64, 66, 67, 76, 77]);

function initTrendErrorDialog(): void {
  const rbTrend = document.getElementById('rbTrend') as HTMLInputElement | null;
  const rbError = document.getElementById('rbError') as HTMLInputElement | null;
  const trendPanel = document.getElementById('trendPanel');
  const errorPanel = document.getElementById('errorPanel');
  const stackedHint = document.getElementById('stackedHint');
  const selTrend = document.getElementById('selTrend') as HTMLSelectElement | null;
  const polyRow = document.getElementById('polyRow');
  const selPoly = document.getElementById('selPoly') as HTMLSelectElement | null;
  const chkEq = document.getElementById('chkEq') as HTMLInputElement | null;
  const chkR2 = document.getElementById('chkR2') as HTMLInputElement | null;
  const selError = document.getElementById('selError') as HTMLSelectElement | null;
  const amtRow = document.getElementById('amtRow');
  const inpAmt = document.getElementById('inpAmt') as HTMLInputElement | null;
  const statusMsg = document.getElementById('statusMsg');
  const btnApply = document.getElementById('btnApply');
  const btnCancel = document.getElementById('btnCancel');
  if (!rbTrend || !rbError || !btnApply) return;

  const getChartObj = () => {
    try {
      const app = window.wps?.EtApplication?.() ?? (window as any).Application;
      const co = app?.ActiveChart?.Parent;
      return { app, co: co && co.ShapeRange ? co : null };
    } catch {
      return { app: null, co: null };
    }
  };

  const syncPanels = () => {
    const isTrend = rbTrend.checked;
    trendPanel?.classList.toggle('hidden', !isTrend);
    errorPanel?.classList.toggle('hidden', isTrend);
  };

  const { co: initCo } = getChartObj();
  if (initCo && STACKED_2D_TYPES.has(Number(initCo.Chart?.ChartType ?? 0))) {
    rbTrend.disabled = true;
    rbError.checked = true;
    stackedHint?.classList.remove('hidden');
  }
  syncPanels();

  rbTrend.onchange = syncPanels;
  rbError.onchange = syncPanels;
  if (selTrend) {
    selTrend.onchange = () => polyRow?.classList.toggle('hidden', selTrend.value !== 'polynomial');
  }
  if (selError) {
    selError.onchange = () => {
      amtRow?.classList.toggle('hidden', selError.value === 'stdError');
      if (selError.value === 'percent' && inpAmt && inpAmt.value === '1') inpAmt.value = '5';
    };
  }

  btnApply.onclick = () => {
    const { app, co } = getChartObj();
    if (!app || !co) {
      if (statusMsg) statusMsg.textContent = '[IC-E005] 请先选中工作表中的嵌入式图表。';
      return;
    }
    const mode = rbTrend.checked ? 'trendline' : 'errorBar';
    const res = applyWpsTrendlineOrErrorBar(app.ActiveWorkbook, app.ActiveSheet, co, {
      mode,
      trendlineKind: (selTrend?.value ?? 'linear') as TrendlineKind,
      polynomialOrder: Number(selPoly?.value ?? 2),
      displayEquation: chkEq?.checked ?? true,
      displayRSquared: chkR2?.checked ?? true,
      errorBarKind: (selError?.value ?? 'stdDev') as ErrorBarKind,
      errorBarAmount: Math.max(0.0001, Number(inpAmt?.value ?? 1) || 1)
    });
    if (statusMsg) statusMsg.textContent = res.success ? res.message : `[${res.errorCode}] ${res.message}`;
    if (res.success) window.close();
  };

  if (btnCancel) btnCancel.onclick = () => window.close();
}

if (typeof document !== 'undefined') {
  document.addEventListener('DOMContentLoaded', initTrendErrorDialog);
}
