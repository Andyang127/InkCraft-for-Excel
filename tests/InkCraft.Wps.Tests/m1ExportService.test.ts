import { describe, expect, it } from 'vitest';
import { exportWpsChart } from '../../src/InkCraft.Wps/src/export/wpsChartExportService';

describe('M1 WPS Honest Export Service', () => {
  it('calls Chart.Export and honestly reports host 96 DPI without falsifying 300 DPI', () => {
    let exportedPath = '';
    let exportedFilter = '';
    const co: any = {
      Width: 480,
      Height: 300,
      Chart: {
        Export: (p: string, f: string) => {
          exportedPath = p;
          exportedFilter = f;
          return true;
        }
      }
    };

    const res = exportWpsChart(co, { outputPath: 'C:\\temp\\chart.png', format: 'PNG', requestedDpi: 300 });
    expect(res.success).toBe(true);
    expect(exportedPath).toBe('C:\\temp\\chart.png');
    expect(exportedFilter).toBe('PNG');
    expect(res.effectiveDpi).toBe(96);
    expect(res.dpiDisclaimer).toContain('96 DPI');
    expect(co.Width).toBe(480); // NEVER mutated!
    expect(co.Height).toBe(300);
  });

  it('returns IC-E009 cleanly if host Chart.Export is unavailable', () => {
    const co: any = { Width: 480, Height: 300, Chart: {} };
    const res = exportWpsChart(co, { outputPath: 'C:\\temp\\chart.png', format: 'PNG' });
    expect(res.success).toBe(false);
    expect(res.errorCode).toBe('IC-E009');
  });
});
