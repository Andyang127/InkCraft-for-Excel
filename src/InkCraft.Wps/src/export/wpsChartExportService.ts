import { ErrorCodes } from '../charts/types';

export interface WpsExportOptions {
  outputPath: string;
  format?: 'PNG' | 'JPG';
  requestedDpi?: number;
}

export interface WpsExportResult {
  success: boolean;
  errorCode?: string;
  message: string;
  effectiveDpi: number;
  dpiDisclaimer: string;
}

/**
 * WPS JSAPI native Chart.Export outputs at host native 96 DPI.
 * Per spec §7.5: NEVER resize ChartObject.Width/Height and NEVER falsely claim 300 DPI.
 */
export function exportWpsChart(chartObj: any, options: WpsExportOptions): WpsExportResult {
  const disclaimer = '提示：WPS JSAPI 原生 Chart.Export 上限为 96 DPI；如需 300 DPI 或无损 EMF 矢量图，建议使用 Excel 端导出或在 WPS 中复制图表作为增强型图元文件粘贴至报告。';
  if (!chartObj?.Chart || typeof chartObj.Chart.Export !== 'function') {
    return {
      success: false,
      errorCode: ErrorCodes.HostCapabilityUnsupported,
      message: '当前 WPS 宿主未开放 Chart.Export 接口，请使用右键“另存为图片”或复制粘贴至文档。',
      effectiveDpi: 0,
      dpiDisclaimer: disclaimer
    };
  }

  const fmt = options.format ?? 'PNG';
  try {
    const ok = chartObj.Chart.Export(options.outputPath, fmt);
    if (ok === false) {
      return {
        success: false,
        errorCode: ErrorCodes.HostCapabilityUnsupported,
        message: 'WPS 图表导出返回失败，请检查目标路径可写权限。',
        effectiveDpi: 96,
        dpiDisclaimer: disclaimer
      };
    }
    return {
      success: true,
      message: `已导出 WPS 原生 ${fmt}（实际分辨率 96 DPI）：${options.outputPath}`,
      effectiveDpi: 96,
      dpiDisclaimer: disclaimer
    };
  } catch (err) {
    return {
      success: false,
      errorCode: ErrorCodes.HostCapabilityUnsupported,
      message: `WPS 导出异常：${err instanceof Error ? err.message : String(err)}`,
      effectiveDpi: 96,
      dpiDisclaimer: disclaimer
    };
  }
}
