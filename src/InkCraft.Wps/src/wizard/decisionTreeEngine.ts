import rawTree from '../../../../shared/decision-tree/decision-tree.json';
import { getAllChartTerms, getChartTerm } from '../copy/terminologyRegistry';

export interface SelectionProfile {
  hasSelection: boolean;
  totalRows: number;
  totalCols: number;
  numericCols: number;
  address?: string;
}

export interface SelectionMatchResult {
  isCompatible: boolean;
  badgeText: string;
  detailHint: string;
}

export interface ChartRecommendation {
  key: string;
  name: string;
  aliases: string[];
  tier: string;
  summary: string;
  requiredColumnsHint: string;
  minCols: number;
  minNumericCols: number;
  canCreateDirectly: boolean;
  actionHint: string;
  sampleTable: Array<Array<string | number>>;
}

export interface DecisionBranch {
  condition: string;
  charts: ChartRecommendation[];
}

export interface DecisionGoal {
  id: string;
  label: string;
  branches: DecisionBranch[];
}

const DIRECT_CHART_KEYS = new Set([
  'pareto', 'spc', 'histogram', 'boxplot',
  'gantt', 'dumbbell', 'tornado', 'quadrant', 'lollipop',
  'slope', 'step', 'bullet', 'gauge', 'mekko', 'waffle', 'rose', 'panel'
]);

export function isDirectChartKey(key: string): boolean {
  return DIRECT_CHART_KEYS.has(String(key ?? '').trim().toLowerCase());
}

export function getRequiredColumnsHint(key: string): string {
  const term = getChartTerm(key);
  return term?.requiredColumns ?? '请选中包含表头的连续数据区域（类别列 + 数值列）';
}

function buildRec(key: string, fallbackName: string, fallbackTier: string): ChartRecommendation {
  const term = getChartTerm(key);
  const canCreateDirectly = isDirectChartKey(key);
  return {
    key,
    name: term?.canonicalName ?? fallbackName,
    aliases: term ? [...term.aliases] : [],
    tier: term?.tier ?? fallbackTier,
    summary: term?.summary ?? '',
    requiredColumnsHint: getRequiredColumnsHint(key),
    minCols: term?.minCols ?? 2,
    minNumericCols: term?.minNumericCols ?? 1,
    canCreateDirectly,
    actionHint: canCreateDirectly
      ? '选中符合结构的数据后点击「基于当前选区生成」，或先点击「插入标准示例数据」快速体验。'
      : '请通过表格「插入 → 图表」创建原生图表，再使用墨语「原生增强 / 样式提纯」优化呈现。',
    sampleTable: term ? term.sampleTable.map((r) => [...r]) : []
  };
}

let cachedGoals: DecisionGoal[] | null = null;
let cachedUnique: ChartRecommendation[] | null = null;

export function getDecisionTreeGoals(): DecisionGoal[] {
  if (cachedGoals) return cachedGoals;
  cachedGoals = (rawTree.goals ?? []).map((g) => ({
    id: g.id,
    label: g.label,
    branches: (g.branches ?? []).map((b) => ({
      condition: b.condition,
      charts: (b.charts ?? []).map((c) => buildRec(c.key, c.name, c.tier))
    }))
  }));
  return cachedGoals;
}

export function getAllWizardCharts(): ChartRecommendation[] {
  if (cachedUnique) return cachedUnique;
  const seen = new Set<string>();
  const out: ChartRecommendation[] = [];
  for (const term of getAllChartTerms()) {
    const k = term.key.toLowerCase();
    if (!seen.has(k)) {
      seen.add(k);
      out.push(buildRec(term.key, term.canonicalName, term.tier));
    }
  }
  for (const g of getDecisionTreeGoals()) {
    for (const b of g.branches) {
      for (const c of b.charts) {
        const k = c.key.toLowerCase();
        if (!seen.has(k)) {
          seen.add(k);
          out.push(c);
        }
      }
    }
  }
  cachedUnique = out;
  return cachedUnique;
}

export function recommendCharts(goalId: string, branchIndex: number): ChartRecommendation[] {
  if (!goalId || branchIndex < 0) return [];
  const goal = getDecisionTreeGoals().find((g) => g.id.toLowerCase() === goalId.trim().toLowerCase());
  if (!goal || branchIndex >= goal.branches.length) return [];
  return goal.branches[branchIndex].charts;
}

export function searchWizardCharts(query: string): ChartRecommendation[] {
  const q = String(query ?? '').trim().toLowerCase();
  if (!q) return getAllWizardCharts();
  return getAllWizardCharts().filter(
    (c) =>
      c.key.toLowerCase().includes(q) ||
      c.name.toLowerCase().includes(q) ||
      c.summary.toLowerCase().includes(q) ||
      c.requiredColumnsHint.toLowerCase().includes(q) ||
      c.aliases.some((a) => a.toLowerCase().includes(q))
  );
}

export function evaluateWizardSelectionMatch(
  chartKey: string,
  profile?: SelectionProfile | null
): SelectionMatchResult {
  if (!profile || !profile.hasSelection || profile.totalRows <= 0 || profile.totalCols <= 0) {
    return {
      isCompatible: false,
      badgeText: '待选数据',
      detailHint: '请先在工作表选中数据区域，或点击「插入标准示例数据」。'
    };
  }
  const term = getChartTerm(chartKey);
  const minCols = term?.minCols ?? 2;
  const minNumeric = term?.minNumericCols ?? 1;
  const k = chartKey.toLowerCase();
  const minRows = k === 'gauge' || k === 'waffle' ? 1 : 2;

  if (profile.totalCols >= minCols && profile.numericCols >= minNumeric && profile.totalRows >= minRows) {
    return {
      isCompatible: true,
      badgeText: '选区已匹配',
      detailHint: `当前选区（${profile.totalCols} 列，${profile.numericCols} 数值列）符合该图表结构，可直接一键生成。`
    };
  }
  return {
    isCompatible: false,
    badgeText: `需 ≥${minCols} 列`,
    detailHint: `该图表需要至少 ${minCols} 列（含 ${minNumeric} 列数值），当前选区为 ${profile.totalCols} 列（${profile.numericCols} 数值列）。`
  };
}
