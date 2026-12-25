import rawGlossary from '../../../../shared/copy/terminology-glossary.json';

export interface ChartTermEntry {
  key: string;
  canonicalName: string;
  ribbonLabel: string;
  aliases: string[];
  tier: string;
  minCols: number;
  minNumericCols: number;
  summary: string;
  requiredColumns: string;
  sampleTable: Array<Array<string | number>>;
}

export const FORBIDDEN_USER_COPY: readonly string[] = rawGlossary.forbiddenWords;

const CHARTS: ChartTermEntry[] = rawGlossary.charts as ChartTermEntry[];
const CHART_MAP = new Map<string, ChartTermEntry>(CHARTS.map((c) => [c.key.toLowerCase(), c]));
const GROUPS: Record<string, string> = rawGlossary.groups;
const CONTROLS: Record<string, { label: string; screenTip: string; superTip: string }> = rawGlossary.controls;

export function getAllChartTerms(): ChartTermEntry[] {
  return CHARTS;
}

export function getChartTerm(key?: string | null): ChartTermEntry | undefined {
  if (!key) return undefined;
  return CHART_MAP.get(key.trim().toLowerCase());
}

export function formatChartDisplayTitle(entry: ChartTermEntry): string {
  return entry.aliases.length > 0
    ? `${entry.canonicalName}（${entry.aliases.slice(0, 2).join(' / ')}）`
    : entry.canonicalName;
}

export function getGroupLabel(groupId: string): string {
  return GROUPS[groupId] ?? groupId;
}

export function getControlLabel(controlId: string): string {
  return CONTROLS[controlId]?.label ?? controlId;
}

export function getControlCopy(controlId: string) {
  return CONTROLS[controlId];
}
