import { readSelectionBatched, readSelectionMetadata } from './wpsBatchAdapter';

let lastKey = '';

function updatePane(includeValues: boolean): void {
  const statusEl = document.getElementById('status');
  const latencyEl = document.getElementById('latency');
  const dpiEl = document.getElementById('dpi');
  if (!statusEl || !latencyEl || !dpiEl) return;

  dpiEl.textContent = `DPI 缩放：${Math.round((window.devicePixelRatio || 1) * 100)}%`;

  const app = window.wps?.EtApplication?.();
  if (!app) {
    statusEl.textContent = '未检测到 WPS EtApplication 上下文';
    return;
  }

  const t0 = performance.now();
  const snap = includeValues ? readSelectionBatched(app) : readSelectionMetadata(app);
  const elapsed = Math.round(performance.now() - t0);

  const summary =
    snap.kind === 'Chart'
      ? `对象类型：Chart\n名称：${snap.chartName}\nChartType：${snap.chartType ?? '-'}`
      : snap.kind === 'Range'
      ? `对象类型：Range\n工作表：${snap.sheetName}\n地址：${snap.address} (${snap.rows} 行 × ${snap.cols} 列)`
      : '对象类型：无有效选区';

  if (summary !== lastKey || includeValues) {
    lastKey = summary;
    statusEl.textContent = summary;
    latencyEl.textContent = `${includeValues ? '批读耗时' : '同步耗时'}：${elapsed} ms`;
  }
}

window.addEventListener('DOMContentLoaded', () => {
  const btn = document.getElementById('refreshBtn');
  btn?.addEventListener('click', () => {
    lastKey = '';
    updatePane(true);
  });
  updatePane(false);
  window.setInterval(() => updatePane(false), 250);
});
