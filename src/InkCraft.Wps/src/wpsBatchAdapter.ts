export interface WpsRangeLike {
  Address: string;
  Rows: { Count: number };
  Columns: { Count: number };
  Worksheet?: { Name: string };
  Value2: unknown;
}

export interface WpsChartLike {
  Name?: string;
  ChartType?: number;
}

export interface WpsAppLike {
  ActiveChart?: WpsChartLike | null;
  Selection?: WpsRangeLike | null;
  ActiveSheet?: { Name?: string; UsedRange?: WpsRangeLike | null } | null;
  Intersect?: (a: WpsRangeLike, b: WpsRangeLike) => WpsRangeLike | null;
}

export interface BatchSelectionSnapshot {
  kind: 'Chart' | 'Range' | 'None';
  sheetName: string;
  address: string;
  rows: number;
  cols: number;
  chartName?: string;
  chartType?: number;
  values?: unknown[][];
}

function normalizeValue2(raw: unknown): unknown[][] {
  if (raw === null || raw === undefined) {
    return [];
  }
  if (Array.isArray(raw)) {
    if (raw.length === 0) return [];
    if (Array.isArray(raw[0])) {
      return raw as unknown[][];
    }
    return [raw];
  }
  return [[raw]];
}

export function readSelectionBatched(app: WpsAppLike): BatchSelectionSnapshot {
  try {
    if (app.ActiveChart) {
      return {
        kind: 'Chart',
        sheetName: app.ActiveSheet?.Name ?? '',
        address: '',
        rows: 0,
        cols: 0,
        chartName: app.ActiveChart.Name ?? '(未命名图表)',
        chartType: app.ActiveChart.ChartType
      };
    }
  } catch {
    // ActiveChart throws when no chart is selected in some WPS builds
  }

  const sel = app.Selection;
  if (!sel || !sel.Rows || !sel.Columns) {
    return { kind: 'None', sheetName: '', address: '', rows: 0, cols: 0 };
  }

  let effectiveRange: WpsRangeLike = sel;
  const used = app.ActiveSheet?.UsedRange;
  if (used && typeof app.Intersect === 'function') {
    try {
      const intersected = app.Intersect(sel, used);
      if (intersected) {
        effectiveRange = intersected;
      }
    } catch {
      // keep sel if Intersect unavailable
    }
  }

  const matrix = normalizeValue2(effectiveRange.Value2);
  return {
    kind: 'Range',
    sheetName: effectiveRange.Worksheet?.Name ?? app.ActiveSheet?.Name ?? '',
    address: effectiveRange.Address ?? '',
    rows: effectiveRange.Rows.Count,
    cols: effectiveRange.Columns.Count,
    values: matrix
  };
}
