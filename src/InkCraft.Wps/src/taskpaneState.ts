import { auditWpsChart, type ChartAuditReport } from './engine/wpsChartAudit';
import { extractWpsMetadata, type WpsMetadataPayload } from './poc2/wpsAuxWriter';
import { readSelectionMetadata, type WpsAppLike } from './wpsBatchAdapter';

export type TaskPaneMode = 'empty' | 'range' | 'inkcraft_chart' | 'native_chart';

export interface TaskPaneViewState {
  mode: TaskPaneMode;
  sheetName: string;
  address: string;
  rows: number;
  cols: number;
  chartName?: string;
  meta?: WpsMetadataPayload | null;
  auditReport?: ChartAuditReport;
  signature: string;
}

export function resolveTaskPaneViewState(app: WpsAppLike & { ActiveChart?: any }): TaskPaneViewState {
  const snap = readSelectionMetadata(app);
  if (snap.kind === 'Chart') {
    let meta: WpsMetadataPayload | null = null;
    try {
      const alt = String(app.ActiveChart?.Parent?.ShapeRange?.AlternativeText ?? '');
      meta = extractWpsMetadata(alt);
    } catch {
      meta = null;
    }

    if (meta) {
      return {
        mode: 'inkcraft_chart',
        sheetName: snap.sheetName,
        address: meta.sourceRange,
        rows: meta.sourceRows ?? 0,
        cols: meta.sourceCols ?? 0,
        chartName: snap.chartName,
        meta,
        signature: `ic|${meta.id}|${meta.themeId ?? ''}|${meta.canvasPreset ?? ''}|${meta.sourceFingerprint ?? ''}`
      };
    }

    const auditReport = auditWpsChart(app.ActiveChart);
    return {
      mode: 'native_chart',
      sheetName: snap.sheetName,
      address: '',
      rows: 0,
      cols: 0,
      chartName: snap.chartName,
      auditReport,
      signature: `nat|${snap.sheetName}|${snap.chartName}|${auditReport.passCount}`
    };
  }

  if (snap.kind === 'Range') {
    return {
      mode: 'range',
      sheetName: snap.sheetName,
      address: snap.address,
      rows: snap.rows,
      cols: snap.cols,
      signature: `rng|${snap.sheetName}|${snap.address}|${snap.rows}x${snap.cols}`
    };
  }

  return {
    mode: 'empty',
    sheetName: snap.sheetName,
    address: '',
    rows: 0,
    cols: 0,
    signature: 'empty'
  };
}
