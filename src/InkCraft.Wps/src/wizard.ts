import { getDecisionTreeGoals, type ChartRecommendation, type DecisionGoal } from './wizard/decisionTreeEngine';
import { createWpsChartFromSelection, type SupportedChartType } from './engine/wpsChartRefreshEngine';
import { loadWpsSettings } from './config/wpsSettingsStore';

declare global {
  interface Window {
    Application?: any;
  }
}

function initWizard(): void {
  const goalList = document.getElementById('goalList');
  const branchList = document.getElementById('branchList');
  const chartList = document.getElementById('chartList');
  const detailTitle = document.getElementById('detailTitle');
  const detailTier = document.getElementById('detailTier');
  const detailCols = document.getElementById('detailCols');
  const detailHint = document.getElementById('detailHint');
  const statusEl = document.getElementById('wizardStatus');
  const btnCreate = document.getElementById('btnCreate') as HTMLButtonElement | null;
  const btnClose = document.getElementById('btnClose') as HTMLButtonElement | null;
  if (!goalList || !branchList || !chartList || !btnCreate) return;

  const goals: DecisionGoal[] = getDecisionTreeGoals();
  let selectedGoalIdx = 0;
  let selectedBranchIdx = 0;
  let selectedChart: ChartRecommendation | null = null;

  const renderDetail = (rec: ChartRecommendation | null) => {
    selectedChart = rec;
    if (!rec) {
      btnCreate.disabled = true;
      return;
    }
    if (detailTitle) detailTitle.textContent = rec.name;
    if (detailTier) {
      detailTier.textContent = rec.canCreateDirectly
        ? `墨语内置引擎支持（类别：${rec.tier}）`
        : 'WPS 原生图表（配合墨语「原生增强」使用）';
    }
    if (detailCols) detailCols.textContent = rec.requiredColumnsHint;
    if (detailHint) detailHint.textContent = rec.actionHint;
    btnCreate.disabled = !rec.canCreateDirectly;
    btnCreate.textContent = rec.canCreateDirectly ? `一键生成「${rec.name}」` : '请使用表格原生插入';
  };

  const renderCharts = () => {
    chartList.innerHTML = '';
    const charts = goals[selectedGoalIdx]?.branches[selectedBranchIdx]?.charts ?? [];
    charts.forEach((c, idx) => {
      const div = document.createElement('div');
      div.className = 'item' + (idx === 0 ? ' active' : '');
      div.textContent = `${c.name} ${c.canCreateDirectly ? '[墨语]' : '[原生]'}`;
      div.onclick = () => {
        Array.from(chartList.children).forEach((el) => el.classList.remove('active'));
        div.classList.add('active');
        renderDetail(c);
      };
      chartList.appendChild(div);
    });
    renderDetail(charts[0] ?? null);
  };

  const renderBranches = () => {
    branchList.innerHTML = '';
    const branches = goals[selectedGoalIdx]?.branches ?? [];
    branches.forEach((b, idx) => {
      const div = document.createElement('div');
      div.className = 'item' + (idx === selectedBranchIdx ? ' active' : '');
      div.textContent = b.condition;
      div.onclick = () => {
        selectedBranchIdx = idx;
        renderBranches();
        renderCharts();
      };
      branchList.appendChild(div);
    });
  };

  const renderGoals = () => {
    goalList.innerHTML = '';
    goals.forEach((g, idx) => {
      const div = document.createElement('div');
      div.className = 'item' + (idx === selectedGoalIdx ? ' active' : '');
      div.textContent = g.label;
      div.onclick = () => {
        selectedGoalIdx = idx;
        selectedBranchIdx = 0;
        renderGoals();
        renderBranches();
        renderCharts();
      };
      goalList.appendChild(div);
    });
  };

  btnCreate.onclick = () => {
    if (!selectedChart || !selectedChart.canCreateDirectly) return;
    const app = window.wps?.EtApplication?.() ?? window.Application;
    if (!app) {
      if (statusEl) statusEl.textContent = '未检测到 WPS Application 环境。';
      return;
    }
    const wb = app.ActiveWorkbook;
    const sheet = app.ActiveSheet;
    const sel = app.Selection;
    const { settings } = loadWpsSettings();
    if (!wb || !sheet) {
      if (statusEl) statusEl.textContent = '请先打开工作簿并选中有效数据区域。';
      return;
    }
    const res = createWpsChartFromSelection(wb, sheet, sel, {
      chartType: selectedChart.key as SupportedChartType,
      themeId: settings.defaultThemeId,
      canvasPreset: settings.defaultCanvasPreset,
      auxMode: settings.defaultAuxMode === 'sameSheetRight' ? 'sameSheetRight' : 'dedicatedSheet'
    });
    if (statusEl) statusEl.textContent = res.message;
    if (res.success) {
      window.close();
    }
  };

  if (btnClose) btnClose.onclick = () => window.close();

  renderGoals();
  renderBranches();
  renderCharts();
}

if (typeof document !== 'undefined') {
  document.addEventListener('DOMContentLoaded', initWizard);
}
