export interface SeriesStyleSnapshot {
  index: number;
  fillRgb?: number;
  lineRgb?: number;
  hasDataLabels?: boolean;
  dataLabelNumberFormat?: string;
  trendlineCount?: number;
  hasErrorBars?: boolean;
}

export interface ChartStyleSnapshot {
  chartAreaBorderVisible?: boolean;
  hasLegend?: boolean;
  legendPosition?: number;
  hasMajorGridlines?: boolean;
  valueAxisNumberFormat?: string;
  valueAxisMinScale?: number;
  valueAxisMinIsAuto?: boolean;
  valueAxisMaxScale?: number;
  valueAxisMaxIsAuto?: boolean;
  categoryReversePlotOrder?: boolean;
  categoryTickLabelPosition?: number;
  primaryValueAxisLineRgb?: number;
  primaryValueAxisTickRgb?: number;
  primaryValueAxisTitleRgb?: number;
  secondaryValueAxisLineRgb?: number;
  secondaryValueAxisTickRgb?: number;
  secondaryValueAxisTitleRgb?: number;
  seriesColors: SeriesStyleSnapshot[];
  groupMembers?: Record<string, ChartStyleSnapshot>;
}

export function buildSnapshotKey(
  workbookId: string,
  sheetId: string,
  objectOrGroupId: string,
  objectKind: string
): string {
  return `${workbookId}|${sheetId}|${objectOrGroupId}|${objectKind}`;
}

export class StyleSnapshotStore {
  private capacity: number;
  private readonly map = new Map<string, { workbookId: string; snapshot: ChartStyleSnapshot }>();

  constructor(capacity = 20) {
    this.capacity = Math.max(1, capacity);
  }

  get maxCapacity(): number {
    return this.capacity;
  }

  get size(): number {
    return this.map.size;
  }

  setCapacity(capacity: number): void {
    this.capacity = Math.max(1, Math.floor(capacity));
    while (this.map.size > this.capacity) {
      const oldestKey = this.map.keys().next().value;
      if (oldestKey === undefined) break;
      this.map.delete(oldestKey);
    }
  }

  put(key: string, snapshot: ChartStyleSnapshot): void {
    const workbookId = key.split('|')[0] ?? '';
    if (this.map.has(key)) {
      this.map.delete(key);
    } else if (this.map.size >= this.capacity) {
      const oldestKey = this.map.keys().next().value;
      if (oldestKey !== undefined) this.map.delete(oldestKey);
    }
    this.map.set(key, { workbookId, snapshot });
  }

  get(key: string): ChartStyleSnapshot | undefined {
    const entry = this.map.get(key);
    if (!entry) return undefined;
    // Refresh MRU order
    this.map.delete(key);
    this.map.set(key, entry);
    return entry.snapshot;
  }

  removeByWorkbook(workbookId: string): void {
    const target = workbookId.toLowerCase();
    for (const [k, v] of Array.from(this.map.entries())) {
      if (v.workbookId.toLowerCase() === target) {
        this.map.delete(k);
      }
    }
  }
}
