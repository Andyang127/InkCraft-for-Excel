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

export interface SelectionMetadataSnapshot {
  kind: 'Chart' | 'Range' | 'None';
  sheetName: string;
  address: string;
  rows: number;
  cols: number;
  chartName?: string;
  chartType?: number;
}

export interface BatchSelectionSnapshot extends SelectionMetadataSnapshot {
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

function resolveEffectiveRange(app: WpsAppLike): { kind: 'Chart'; snapshot: SelectionMetadataSnapshot } | { kind: 'Range'; range: WpsRangeLike; snapshot: SelectionMetadataSnapshot } | { kind: 'None'; snapshot: SelectionMetadataSnapshot } {
  try {
    if (app.ActiveChart) {
      return {
        kind: 'Chart',
        snapshot: {
          kind: 'Chart',
          sheetName: app.ActiveSheet?.Name ?? '',
          address: '',
          rows: 0,
          cols: 0,
          chartName: app.ActiveChart.Name ?? '(未命名图表)',
          chartType: app.ActiveChart.ChartType
        }
      };
    }
  } catch {
    // ActiveChart throws when no chart is selected in some WPS builds
  }

  const sel = app.Selection;
  if (!sel || !sel.Rows || !sel.Columns) {
    return { kind: 'None', snapshot: { kind: 'None', sheetName: '', address: '', rows: 0, cols: 0 } };
  }

  let effectiveRange: WpsRangeLike = sel;
  const used = app.ActiveSheet?.UsedRange;
  if (used && typeof app.Intersect === 'function') {
    try {
      const intersected = app.Intersect(sel, used);
      if (!intersected) {
        // Selection does not intersect UsedRange (e.g. empty column Z:Z) -> IC-E001, never read uncropped Value2
        return { kind: 'None', snapshot: { kind: 'None', sheetName: app.ActiveSheet?.Name ?? '', address: '', rows: 0, cols: 0 } };
      }
      effectiveRange = intersected;
    } catch {
      // keep sel if Intersect API throws
    }
  }

  return {
    kind: 'Range',
    range: effectiveRange,
    snapshot: {
      kind: 'Range',
      sheetName: effectiveRange.Worksheet?.Name ?? app.ActiveSheet?.Name ?? '',
      address: effectiveRange.Address ?? '',
      rows: effectiveRange.Rows.Count,
      cols: effectiveRange.Columns.Count
    }
  };
}

/** Lightweight metadata probe for TaskPane passive sync: NEVER reads Range.Value2 over IPC. */
export function readSelectionMetadata(app: WpsAppLike): SelectionMetadataSnapshot {
  return resolveEffectiveRange(app).snapshot;
}

/** Explicit data read: fetches 2D Range.Value2 in a single batched IPC call after UsedRange cropping. */
export function readSelectionBatched(app: WpsAppLike): BatchSelectionSnapshot {
  const resolved = resolveEffectiveRange(app);
  if (resolved.kind !== 'Range') {
    return resolved.snapshot;
  }

  return {
    ...resolved.snapshot,
    values: normalizeValue2(resolved.range.Value2)
  };
}
