import { loadWpsSettings } from './config/wpsSettingsStore';
import { createWpsChartFromSelection, type SupportedChartType } from './engine/wpsChartRefreshEngine';
import { applyWpsRenderPreferences } from './styling/wpsChartThemeStyler';
import { renderChartSchematicSvg } from './ui/chartSchematicSvg';
import {
  evaluateWizardSelectionMatch,
  getDecisionTreeGoals,
  searchWizardCharts,
  type ChartRecommendation,
  type DecisionGoal,
  type SelectionProfile
} from './wizard/decisionTreeEngine';

declare global {
  interface Window {
    Application?: any;
  }
}

function inspectWpsSelection(): SelectionProfile {
  try {
    const app = window.wps?.EtApplication?.() ?? window.Application;
    const sel = app?.Selection;
    if (!sel) return { hasSelection: false, totalRows: 0, totalCols: 0, numericCols: 0 };
    const raw = sel.Value2;
    const rows: unknown[][] = Array.isArray(raw)
      ? Array.isArray(raw[0])
        ? (raw as unknown[][])
        : [raw]
      : raw !== null && raw !== undefined
        ? [[raw]]
        : [];
    const totalRows = rows.length;
    const totalCols = totalRows > 0 ? rows[0].length : 0;
    if (totalRows === 0 || totalCols === 0) return { hasSelection: false, totalRows: 0, totalCols: 0, numericCols: 0 };

    const startRow = totalRows > 1 ? 1 : 0;
    let numericCols = 0;
    for (let c = 0; c < totalCols; c++) {
      let hasNum = false;
      for (let r = startRow; r < totalRows; r++) {
        const v = rows[r]?.[c];
        if (v !== null && v !== undefined && v !== '' && typeof v !== 'boolean' && Number.isFinite(Number(v))) {
          hasNum = true;
          break;
        }
      }
      if (hasNum) numericCols++;
    }
    return {
      hasSelection: true,
      totalRows,
      totalCols,
      numericCols,
      address: String(sel.Address ?? '').replace(/\$/g, '')
    };
  } catch {
    return { hasSelection: false, totalRows: 0, totalCols: 0, numericCols: 0 };
  }
}

function initWizard(): void {
  const searchInput = document.getElementById('searchInput') as HTMLInputElement | null;
  const btnFilterAll = document.getElementById('btnFilterAll') as HTMLButtonElement | null;
  const btnFilterMatch = document.getElementById('btnFilterMatch') as HTMLButtonElement | null;
  const infoBar = document.getElementById('selectionInfoBar');
  const goalList = document.getElementById('goalList');
  const branchTitle = document.getElementById('branchTitle');
  const branchList = document.getElementById('branchList');
  const chartListTitle = document.getElementById('chartListTitle');
  const chartList = document.getElementById('chartList');
  const detailIcon = document.getElementById('detailIcon') as HTMLImageElement | null;
  const detailTitle = document.getElementById('detailTitle');
  const matchBadge = document.getElementById('matchBadge');
  const detailAliases = document.getElementById('detailAliases');
  const detailSummary = document.getElementById('detailSummary');
  const detailCols = document.getElementById('detailCols');
  const detailMatchHint = document.getElementById('detailMatchHint');
  const schematicHost = document.getElementById('schematicHost');
  const sampleWrap = document.getElementById('sampleTableWrap');
  const detailHint = document.getElementById('detailHint');
  const statusEl = document.getElementById('wizardStatus');
  const btnCreate = document.getElementById('btnCreate') as HTMLButtonElement | null;
  const btnInsertSample = document.getElementById('btnInsertSample') as HTMLButtonElement | null;
  const btnInsertAndCreate = document.getElementById('btnInsertAndCreate') as HTMLButtonElement | null;
  const btnClose = document.getElementById('btnClose') as HTMLButtonElement | null;
  const btnTitleClose = document.getElementById('btnTitleClose') as HTMLButtonElement | null;
  if (!goalList || !branchList || !chartList || !btnCreate) return;

  let profile = inspectWpsSelection();
  let matchOnly = false;

  const getCompatibleCharts = () =>
    profile.hasSelection
      ? searchWizardCharts('').filter((c) => c.canCreateDirectly && evaluateWizardSelectionMatch(c.key, profile).isCompatible)
      : [];

  const renderSelectionInfoBar = () => {
    if (infoBar) {
      if (profile.hasSelection) {
        infoBar.className = 'winui-infobar success';
        infoBar.textContent = `当前选区 ${profile.address || ''}：${profile.totalRows} 行 × ${profile.totalCols} 列（含 ${profile.numericCols} 列数值）— 已自动标出维度兼容图表。`;
      } else {
        infoBar.className = 'winui-infobar';
        infoBar.textContent = '当前未选中数据区域 — 可先浏览图表结构，或点击左下角「插入示例并一键生成」快速体验。';
      }
    }
    if (btnFilterMatch) {
      const n = getCompatibleCharts().length;
      btnFilterMatch.textContent = profile.hasSelection ? `仅看兼容当前选区 (${n})` : '仅看兼容当前选区';
      btnFilterMatch.disabled = !profile.hasSelection || n === 0;
    }
  };
  renderSelectionInfoBar();

  const goals: DecisionGoal[] = getDecisionTreeGoals();
  let selectedGoalIdx = 0;
  let selectedBranchIdx = 0;
  let selectedChart: ChartRecommendation | null = null;

  const renderSampleTable = (rows: Array<Array<string | number>>) => {
    if (!sampleWrap) return;
    sampleWrap.innerHTML = '';
    if (!rows || rows.length === 0) return;
    const table = document.createElement('table');
    table.className = 'winui-mini-table';
    const maxR = Math.min(rows.length, 5);
    for (let r = 0; r < maxR; r++) {
      const tr = document.createElement('tr');
      for (const val of rows[r]) {
        const cell = document.createElement(r === 0 ? 'th' : 'td');
        cell.textContent = String(val);
        tr.appendChild(cell);
      }
      table.appendChild(tr);
    }
    sampleWrap.appendChild(table);
  };

  const renderDetail = (rec: ChartRecommendation | null) => {
    selectedChart = rec;
    if (!rec) {
      btnCreate.disabled = true;
      if (btnInsertSample) btnInsertSample.disabled = true;
      if (btnInsertAndCreate) btnInsertAndCreate.disabled = true;
      if (detailTitle) detailTitle.textContent = '未找到匹配图表';
      if (schematicHost) schematicHost.innerHTML = '';
      return;
    }
    const match = evaluateWizardSelectionMatch(rec.key, profile);
    if (detailIcon) {
      detailIcon.src = `images/${rec.canCreateDirectly ? rec.key : 'wizard'}.png`;
      detailIcon.onerror = () => { detailIcon.src = 'images/wizard.png'; };
    }
    if (schematicHost) {
      schematicHost.innerHTML = renderChartSchematicSvg(rec.key);
    }
    if (detailTitle) detailTitle.textContent = rec.name;
    if (matchBadge) {
      matchBadge.textContent = rec.canCreateDirectly ? match.badgeText : '原生插入';
      matchBadge.className = 'winui-badge' + (rec.canCreateDirectly && match.isCompatible ? ' match' : ' neutral');
    }
    if (detailAliases) {
      detailAliases.textContent = rec.aliases.length > 0 ? `常见称谓：${rec.aliases.join(' · ')}` : '标准专业图表';
    }
    if (detailSummary) detailSummary.textContent = rec.summary || rec.actionHint;
    if (detailCols) detailCols.textContent = rec.requiredColumnsHint;
    if (detailMatchHint) detailMatchHint.textContent = match.detailHint;
    if (detailHint) detailHint.textContent = rec.actionHint;
    renderSampleTable(rec.sampleTable);
    const hasSample = rec.sampleTable.length >= 2;
    btnCreate.disabled = !rec.canCreateDirectly;
    btnCreate.textContent = rec.canCreateDirectly ? `生成「${rec.name}」` : '请使用表格原生插入';
    if (btnInsertSample) btnInsertSample.disabled = !hasSample;
    if (btnInsertAndCreate) btnInsertAndCreate.disabled = !hasSample || !rec.canCreateDirectly;
  };

  const renderChartCards = (charts: ChartRecommendation[]) => {
    chartList.innerHTML = '';
    charts.forEach((c, idx) => {
      const match = evaluateWizardSelectionMatch(c.key, profile);
      const div = document.createElement('div');
      div.className = 'winui-nav-item' + (idx === 0 ? ' active' : '');
      const iconFile = c.canCreateDirectly ? `${c.key}.png` : 'wizard.png';
      const aliasText = c.aliases.slice(0, 2).join(' / ');

      const rowEl = document.createElement('div');
      rowEl.className = 'chart-row';

      const imgEl = document.createElement('img');
      imgEl.src = `images/${iconFile}`;
      imgEl.onerror = () => { imgEl.src = 'images/wizard.png'; };
      rowEl.appendChild(imgEl);

      const metaEl = document.createElement('div');
      metaEl.className = 'chart-meta';
      const nameEl = document.createElement('div');
      nameEl.textContent = c.name;
      metaEl.appendChild(nameEl);
      if (aliasText) {
        const aliasEl = document.createElement('div');
        aliasEl.className = 'chart-alias';
        aliasEl.textContent = aliasText;
        metaEl.appendChild(aliasEl);
      }
      rowEl.appendChild(metaEl);

      if (c.canCreateDirectly && match.isCompatible) {
        const badgeEl = document.createElement('span');
        badgeEl.className = 'winui-badge match';
        badgeEl.textContent = '已匹配';
        rowEl.appendChild(badgeEl);
      }
      div.appendChild(rowEl);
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
      div.className = 'winui-nav-item' + (idx === selectedBranchIdx ? ' active' : '');
      div.textContent = b.condition;
      div.onclick = () => {
        selectedBranchIdx = idx;
        renderBranches();
        if (chartListTitle) chartListTitle.textContent = '3. 推荐图表';
        renderChartCards(goals[selectedGoalIdx]?.branches[selectedBranchIdx]?.charts ?? []);
      };
      branchList.appendChild(div);
    });
  };

  const renderGoals = () => {
    goalList.innerHTML = '';
    goals.forEach((g, idx) => {
      const div = document.createElement('div');
      div.className = 'winui-nav-item' + (idx === selectedGoalIdx ? ' active' : '');
      div.textContent = g.label;
      div.onclick = () => {
        matchOnly = false;
        btnFilterAll?.classList.add('active');
        btnFilterMatch?.classList.remove('active');
        if (searchInput) searchInput.value = '';
        if (branchTitle) branchTitle.textContent = '2. 数据与业务场景';
        selectedGoalIdx = idx;
        selectedBranchIdx = 0;
        renderGoals();
        renderBranches();
        renderChartCards(goals[selectedGoalIdx]?.branches[0]?.charts ?? []);
      };
      goalList.appendChild(div);
    });
  };

  const refreshView = () => {
    const q = (searchInput?.value ?? '').trim();
    if (q) {
      if (branchTitle) branchTitle.textContent = '检索模式（按名称与别名匹配）';
      let hits = searchWizardCharts(q);
      if (matchOnly) {
        hits = hits.filter((c) => c.canCreateDirectly && evaluateWizardSelectionMatch(c.key, profile).isCompatible);
      }
      if (chartListTitle) chartListTitle.textContent = `匹配结果（${hits.length} 项）`;
      renderChartCards(hits);
      return;
    }
    if (matchOnly) {
      if (branchTitle) branchTitle.textContent = '已按当前选区自动筛选';
      const hits = getCompatibleCharts();
      if (chartListTitle) chartListTitle.textContent = `兼容图表（${hits.length} 款）`;
      renderChartCards(hits);
      return;
    }
    if (branchTitle) branchTitle.textContent = '2. 数据与业务场景';
    if (chartListTitle) chartListTitle.textContent = '3. 推荐图表';
    renderBranches();
    renderChartCards(goals[selectedGoalIdx]?.branches[selectedBranchIdx]?.charts ?? []);
  };

  btnFilterAll?.addEventListener('click', () => {
    matchOnly = false;
    btnFilterAll.classList.add('active');
    btnFilterMatch?.classList.remove('active');
    refreshView();
  });

  btnFilterMatch?.addEventListener('click', () => {
    matchOnly = true;
    btnFilterMatch.classList.add('active');
    btnFilterAll?.classList.remove('active');
    refreshView();
  });

  if (searchInput) {
    searchInput.oninput = refreshView;
  }

  const insertSample = (alsoCreate: boolean) => {
    if (!selectedChart || selectedChart.sampleTable.length < 2) return;
    const app = window.wps?.EtApplication?.() ?? window.Application;
    const wb = app?.ActiveWorkbook;
    if (!wb) {
      if (statusEl) statusEl.textContent = '请先打开工作簿。';
      return;
    }
    try {
      const ws = wb.Worksheets.Add();
      const rows = selectedChart.sampleTable.length;
      const cols = selectedChart.sampleTable[0].length;
      const rng = ws.Range(ws.Cells.Item(1, 1), ws.Cells.Item(rows, cols));
      rng.Value2 = selectedChart.sampleTable;
      rng.Select();
      profile = inspectWpsSelection();
      renderSelectionInfoBar();
      renderDetail(selectedChart);
      if (alsoCreate && selectedChart.canCreateDirectly) {
        const { settings } = loadWpsSettings();
        applyWpsRenderPreferences({
          fontFamily: settings.defaultFontFamily,
          autoPolish: settings.autoApplyPolishOnCreate,
          showDataLabels: settings.showDataLabelsByDefault
        });
        const auxMode = settings.defaultAuxMode === 'sameSheetRight' ? 'sameSheetRight' : 'dedicatedSheet';
        const res = createWpsChartFromSelection(wb, ws, rng, {
          chartType: selectedChart.key as SupportedChartType,
          themeId: settings.defaultThemeId,
          canvasPreset: settings.defaultCanvasPreset,
          auxMode,
          includeHiddenRows: settings.includeHiddenRows
        });
        if (res.success && settings.hideDedicatedAuxSheet && auxMode === 'dedicatedSheet') {
          tryHideAuxSheet(wb);
        }
        if (statusEl) statusEl.textContent = res.success ? res.message : `[${res.errorCode}] ${res.message}`;
        if (res.success && (!res.warnings || res.warnings.length === 0)) window.close();
      } else if (statusEl) {
        statusEl.textContent = `已在新工作表插入「${selectedChart.name}」标准示例数据并自动选中。`;
      }
    } catch (err) {
      if (statusEl) statusEl.textContent = `插入示例数据失败：${err instanceof Error ? err.message : String(err)}`;
    }
  };

  btnInsertSample?.addEventListener('click', () => insertSample(false));
  btnInsertAndCreate?.addEventListener('click', () => insertSample(true));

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
    applyWpsRenderPreferences({
      fontFamily: settings.defaultFontFamily,
      autoPolish: settings.autoApplyPolishOnCreate,
      showDataLabels: settings.showDataLabelsByDefault
    });
    if (!wb || !sheet) {
      if (statusEl) statusEl.textContent = '请先打开工作簿并选中有效数据区域。';
      return;
    }
    const auxMode = settings.defaultAuxMode === 'sameSheetRight' ? 'sameSheetRight' : 'dedicatedSheet';
    const res = createWpsChartFromSelection(wb, sheet, sel, {
      chartType: selectedChart.key as SupportedChartType,
      themeId: settings.defaultThemeId,
      canvasPreset: settings.defaultCanvasPreset,
      auxMode,
      includeHiddenRows: settings.includeHiddenRows
    });
    if (res.success && settings.hideDedicatedAuxSheet && auxMode === 'dedicatedSheet') {
      tryHideAuxSheet(wb);
    }
    if (statusEl) {
      statusEl.textContent = res.success ? res.message : `[${res.errorCode}] ${res.message}`;
    }
    if (res.success && (!res.warnings || res.warnings.length === 0)) {
      window.close();
    } else if (res.success && res.warnings && res.warnings.length > 0 && statusEl) {
      statusEl.textContent = `${res.message}（提示：${res.warnings.join('；')}）`;
    }
  };

  const closeFn = () => window.close();
  btnClose?.addEventListener('click', closeFn);
  btnTitleClose?.addEventListener('click', closeFn);
  window.addEventListener('keydown', (e) => {
    if (e.key === 'Escape') closeFn();
  });

  renderGoals();
  renderBranches();
  renderChartCards(goals[0]?.branches[0]?.charts ?? []);
}

function tryHideAuxSheet(wb: any): void {
  try {
    const count = Number(wb?.Worksheets?.Count ?? 0);
    for (let i = 1; i <= count; i++) {
      const s = wb.Worksheets.Item(i);
      if (String(s?.Name ?? '').toLowerCase() === '_inkcraft_data') {
        s.Visible = 0;
        break;
      }
    }
  } catch { /* ignore */ }
}

if (typeof document !== 'undefined') {
  document.addEventListener('DOMContentLoaded', initWizard);
}
