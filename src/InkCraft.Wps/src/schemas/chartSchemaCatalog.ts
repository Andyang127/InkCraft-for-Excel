import auditRules from '../../../../shared/rules/audit-rules.json';
import boxplotSchema from '../../../../shared/schemas/boxplot.json';
import bulletSchema from '../../../../shared/schemas/bullet.json';
import dumbbellSchema from '../../../../shared/schemas/dumbbell.json';
import ganttSchema from '../../../../shared/schemas/gantt.json';
import gaugeSchema from '../../../../shared/schemas/gauge.json';
import histogramSchema from '../../../../shared/schemas/histogram.json';
import lollipopSchema from '../../../../shared/schemas/lollipop.json';
import mekkoSchema from '../../../../shared/schemas/mekko.json';
import panelSchema from '../../../../shared/schemas/panel.json';
import paretoSchema from '../../../../shared/schemas/pareto.json';
import quadrantSchema from '../../../../shared/schemas/quadrant.json';
import roseSchema from '../../../../shared/schemas/rose.json';
import slopeSchema from '../../../../shared/schemas/slope.json';
import spcSchema from '../../../../shared/schemas/spc.json';
import stepSchema from '../../../../shared/schemas/step.json';
import tornadoSchema from '../../../../shared/schemas/tornado.json';
import waffleSchema from '../../../../shared/schemas/waffle.json';

export const MAX_SAFE_ROWS = 10_000;
export const MAX_SAFE_SERIES = 20;

export interface VisibleWhenCondition {
  field: string;
  equals: string | number | boolean;
}

export interface ChartSchemaField {
  key: string;
  title: string;
  type: string;
  default: string | number | boolean;
  enum?: Array<string | number>;
  enumLabels?: string[];
  'x-ui-section': 'mapping' | 'params' | 'options' | string;
  'x-ui-control': string;
  'x-ui-exclusiveGroup'?: string;
  'x-ui-visibleWhen'?: VisibleWhenCondition;
}

export interface ChartParamSchema {
  schemaVersion: number;
  chartType: string;
  title: string;
  mappingHint: string;
  fields: ChartSchemaField[];
}

const SCHEMA_MAP: Record<string, ChartParamSchema> = {
  pareto: paretoSchema as ChartParamSchema,
  spc: spcSchema as ChartParamSchema,
  histogram: histogramSchema as ChartParamSchema,
  boxplot: boxplotSchema as ChartParamSchema,
  gantt: ganttSchema as ChartParamSchema,
  dumbbell: dumbbellSchema as ChartParamSchema,
  tornado: tornadoSchema as ChartParamSchema,
  quadrant: quadrantSchema as ChartParamSchema,
  lollipop: lollipopSchema as ChartParamSchema,
  slope: slopeSchema as ChartParamSchema,
  step: stepSchema as ChartParamSchema,
  bullet: bulletSchema as ChartParamSchema,
  gauge: gaugeSchema as ChartParamSchema,
  mekko: mekkoSchema as ChartParamSchema,
  waffle: waffleSchema as ChartParamSchema,
  rose: roseSchema as ChartParamSchema,
  panel: panelSchema as ChartParamSchema
};

export function getAllChartSchemaKeys(): string[] {
  return Object.keys(SCHEMA_MAP);
}

export function getChartParamSchema(chartType?: string | null): ChartParamSchema | null {
  if (!chartType) return null;
  return SCHEMA_MAP[chartType.trim().toLowerCase()] ?? null;
}

export function hasInteractiveChartParams(chartType?: string | null): boolean {
  const schema = getChartParamSchema(chartType);
  return Boolean(schema?.fields.some((f) => f['x-ui-section'] === 'params'));
}

export function checkPerformanceRedline(rowCount: number, colCount: number): { exceeded: boolean; message: string } {
  const seriesCount = Math.max(0, colCount - 1);
  if (rowCount > MAX_SAFE_ROWS || seriesCount > MAX_SAFE_SERIES) {
    return {
      exceeded: true,
      message: `当前选区规模为 ${rowCount} 行 × ${colCount} 列，已超出性能安全红线（${MAX_SAFE_ROWS} 行或 ${MAX_SAFE_SERIES} 个系列），继续执行可能导致宿主计算耗时较长。是否仍要继续？`
    };
  }
  return { exceeded: false, message: '' };
}

export function getPlaceholderTitles(): string[] {
  const r1 = auditRules.rules.find((r) => r.id === 'rule_1_title_conclusion') as { placeholderTitles?: string[] } | undefined;
  return r1?.placeholderTitles ?? ['图表标题', 'Chart Title', '标题'];
}

export function isPlaceholderTitle(titleText?: string | null): boolean {
  const trimmed = String(titleText ?? '').trim();
  if (!trimmed) return true;
  return getPlaceholderTitles().some((p) => p.toLowerCase() === trimmed.toLowerCase());
}

export function getLargeAxisThreshold(): number {
  const r5 = auditRules.rules.find((r) => r.id === 'rule_5_number_scale') as { largeAxisThreshold?: number } | undefined;
  return r5?.largeAxisThreshold ?? 10000;
}

export function getDirectLabelMaxSeries(): number {
  const r4 = auditRules.rules.find((r) => r.id === 'rule_4_direct_label') as { maxNonAuxSeries?: number } | undefined;
  return r4?.maxNonAuxSeries ?? 3;
}
