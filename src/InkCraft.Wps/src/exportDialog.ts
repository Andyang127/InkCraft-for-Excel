import { exportWpsChart } from './export/wpsChartExportService';
import { WPS_EXPORT_REQ_KEY } from './ui/wpsDialogBridge';

function initExportDialog(): void {
  const txtPath = document.getElementById('txtPath') as HTMLInputElement | null;
  const statusEl = document.getElementById('exportStatus');
  const btnExport = document.getElementById('btnExport') as HTMLButtonElement | null;
  const btnCancel = document.getElementById('btnCancel') as HTMLButtonElement | null;
  const btnClose = document.getElementById('btnTitleClose') as HTMLButtonElement | null;

  let defaultPath = 'C:\\Users\\Public\\InkCraft_Chart.png';
  try {
    const raw = window.localStorage?.getItem(WPS_EXPORT_REQ_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as { defaultPath?: string };
      if (parsed.defaultPath) defaultPath = parsed.defaultPath;
    }
  } catch {
    // ignore
  }
  if (txtPath) txtPath.value = defaultPath;

  const setStatus = (text: string, kind: 'success' | 'error') => {
    if (!statusEl) return;
    statusEl.className = `winui-infobar ${kind}`;
    statusEl.textContent = text;
  };

  if (btnExport) {
    btnExport.onclick = () => {
      const outPath = (txtPath?.value ?? '').trim();
      if (!outPath) {
        setStatus('请输入有效的导出文件路径。', 'error');
        return;
      }
      const app = window.wps?.EtApplication?.() ?? (window as any).Application;
      const co = app?.ActiveChart?.Parent;
      if (!co || !co.ShapeRange) {
        setStatus('[IC-E005] 请先在工作表中选中嵌入式图表后再导出。', 'error');
        return;
      }
      const res = exportWpsChart(co, { outputPath: outPath, format: 'PNG' });
      if (res.success) {
        setStatus(`${res.message}（${res.dpiDisclaimer}）`, 'success');
      } else {
        setStatus(`[${res.errorCode}] ${res.message}`, 'error');
      }
    };
  }

  const closeFn = () => window.close();
  if (btnCancel) btnCancel.onclick = closeFn;
  if (btnClose) btnClose.onclick = closeFn;
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeFn();
  });
}

if (typeof document !== 'undefined') {
  document.addEventListener('DOMContentLoaded', initExportDialog);
}
