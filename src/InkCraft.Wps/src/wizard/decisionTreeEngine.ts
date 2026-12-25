import rawTree from '../../../../shared/decision-tree/decision-tree.json';

export interface ChartRecommendation {
  key: string;
  name: string;
  tier: string;
  requiredColumnsHint: string;
  canCreateDirectly: boolean;
  actionHint: string;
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

const COLUMN_HINTS: Record<string, string> = {
  pareto: '2列：原因类别 + 频次/金额（自动降序与累计占比）',
  spc: '1–2列：可选批次/时间标签 + 连续观测值（I-MR / 3σ 越界标记）',
  histogram: '1列：连续数值样本（支持 Freedman-Diaconis / Sturges / Scott / 固定箱数）',
  boxplot: '多列（每列一组）或 2列（分组+数值），自动计算四分位与离群点',
  gantt: '3列：任务名称 + 开始日期/序数 + 持续天数（自动倒序排列）',
  dumbbell: '3列：对比项 + 期初值 + 期末值（含正负变化连线）',
  tornado: '3列：对比项 + 左侧数值 + 右侧数值（对称镜像展示）',
  quadrant: '3列：点标签 + X 轴指标 + Y 轴指标（默认均值十字线）',
  lollipop: '2列：类别名称 + 数值（细杆 + 圆点，零基线锚定）',
  slope: '3列：类别名称 + 期初值 + 期末值（上升/下降/持平语义配色）',
  step: '2列：有序 X（时间/档位）+ 阶梯数值 Y（支持先平后跳 hv / 先跳后平 vh）',
  bullet: '4–6列：指标名 + 实际值 + 目标值 + 差/中/优背景阈值',
  gauge: '单值单元格（0%–100% 达成率）或 1行（指标名 + 达成率）',
  mekko: '3列：类别 + 宽度权重（如市场规模）+ 高度指标（如利润率/份额）',
  waffle: '单值百分比（0%–100%）或 1行（名称 + 占比），生成 10×10 条件格式网格',
  rose: '2列：周期标签（如 1–12月）+ 指标值（面积正比平方根半径映射）',
  panel: '宽表（首列为公共 X，其余各列为独立子图）自动锁定全局统一坐标轴',
  column: '2列及以上：类别 + 数值（建议 ≤ 8 项，原生插入后可用墨语 Y 轴归零/去噪）',
  bar: '2列及以上：长类别名 + 数值（原生插入后可用墨语「条形图倒序」）',
  radar: '首列维度名称 + 1–3列对比方案打分（建议 5–8 个维度）',
  line: '首列时间/有序轴 + 1–5列趋势指标（过多系列建议改用面板图）',
  area: '首列时间 + 多列构成数值（原生堆积面积图）',
  stock: '日期 + 开盘/最高/最低/收盘（原生股价图）',
  pie: '2列：类别 + 正数值（建议 ≤ 5 项，否则改用条形图/排列图）',
  treemap: '多级分类列 + 叶子数值列（Excel 2016+ 原生树状图）',
  sunburst: '多级分类列 + 叶子数值列（Excel 2016+ 原生旭日图）',
  waterfall: '2列：科目/阶段 + 正负变动额（Excel 2016+ 原生瀑布图）',
  funnel: '2列：转化环节 + 留存人数/比例（原生漏斗图）',
  scatter: '2列数值：X 指标 + Y 指标（可配合墨语「趋势线/误差线」）',
  bubble: '3列数值：X 指标 + Y 指标 + 气泡面积指标',
  surface: '二维数值矩阵（行标题 × 列标题 × 高度值）',
  map: '2列：省/市/国家名称 + 指标值（原生着色地图）',
  '3d_maps': '经度 + 纬度 + 指标值（Excel 三维地图）'
};

export function isDirectChartKey(key: string): boolean {
  return DIRECT_CHART_KEYS.has(String(key ?? '').trim().toLowerCase());
}

export function getRequiredColumnsHint(key: string): string {
  const k = String(key ?? '').trim().toLowerCase();
  return COLUMN_HINTS[k] ?? '请选中包含表头的连续数据区域（类别列 + 数值列）';
}

let cachedGoals: DecisionGoal[] | null = null;

export function getDecisionTreeGoals(): DecisionGoal[] {
  if (cachedGoals) return cachedGoals;
  cachedGoals = (rawTree.goals ?? []).map((g) => ({
    id: g.id,
    label: g.label,
    branches: (g.branches ?? []).map((b) => ({
      condition: b.condition,
      charts: (b.charts ?? []).map((c) => {
        const canCreateDirectly = isDirectChartKey(c.key);
        return {
          key: c.key,
          name: c.name,
          tier: c.tier,
          requiredColumnsHint: getRequiredColumnsHint(c.key),
          canCreateDirectly,
          actionHint: canCreateDirectly
            ? '选中符合列结构的数据后点击「一键生成」即可直接绘制'
            : '请使用表格「插入 → 图表」创建原生图表，再点击墨语「原生增强 / 一键去噪」'
        };
      })
    }))
  }));
  return cachedGoals;
}

export function recommendCharts(goalId: string, branchIndex: number): ChartRecommendation[] {
  if (!goalId || branchIndex < 0) return [];
  const goal = getDecisionTreeGoals().find((g) => g.id.toLowerCase() === goalId.trim().toLowerCase());
  if (!goal || branchIndex >= goal.branches.length) return [];
  return goal.branches[branchIndex].charts;
}
