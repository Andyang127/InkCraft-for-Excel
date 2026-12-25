# Phase 2 (M2: Full 17-Chart Library, Native Enhancements & Interactive Chart Wizard) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Complete **M2 (`v0.1.0-m2`)** across Excel (2016–365) and WPS Spreadsheet: add the final 2 derived chart calculators (Slope & Step), wire all remaining 8 M2 derived charts into the dual-host engine (total **17 / 17** spec charts live), deliver the 4-tool **「原生增强」** Ribbon group (Y-axis zeroing, bar reverse, trend/error lines, secondary-axis color sync), build the **「选型向导」** driven by `shared/decision-tree/decision-tree.json`, generate 13 new M2 Ribbon icons (31 total), and package `InkCraft-Setup-0.1.0-m2.exe`.

**Architecture:** `SlopeCalculator`, `StepCalculator`, `NativeEnhancementRules`, and `DecisionTreeEngine` live isomorphically in `InkCraft.Core` (C#/.NET 4.8) and `src/InkCraft.Wps/src/` (TypeScript) pinned to `shared/test-cases/m2-derived.json` and `shared/decision-tree/decision-tree.json`. Dedicated `ExcelM2ChartBinder` / `wpsM2ChartBinder` plug into Phase 0C/M1's transactional refresh engine, `CanvasLayoutEngine`, and `StyleSnapshotStore` (preserving `seriesRoles` and `ChartGroup`/`RangeVisual` isolation). Every WPS Ribbon button uses `getImage="GetImage"` resolving to `dist/images/*.png` and every Excel button uses embedded `getImage="GetButtonImage"`.

**Tech Stack:** C# / .NET Framework 4.8 (Excel-DNA 1.8.0, WPF, GDI+, MSTest), TypeScript / ES2020 (WPS JSAPI, esbuild, Vitest), Inno Setup 6.7.3 Unicode.

**Spec:** [docs/InkCraft · 墨语开发规划与 v0.1.0工程规格说明书.md](../../InkCraft%20·%20墨语开发规划与%20v0.1.0工程规格说明书.md) (§2, §4.1, §5.1, §5.3 #6–13, §8.1)

## Global Constraints

- **Offline & Zero-Admin Redline:** Zero outbound network requests; never modify `Program Files`, WPS `oem.ini`, or require UAC (`PrivilegesRequired=lowest`); never force-kill `EXCEL.EXE`, `et.exe`, `wps.exe`, or `wpsoffice.exe`; always preserve existing `OPEN`/`OPEN1..N` entries.
- **Dual-Host Parity & Formula Floor:** C# and TS pass shared JSON fixtures within `1e-9`; Excel 2016 + WPS safe formulas only (no `XLOOKUP`, `FILTER`, `UNIQUE`, `#`, CSE `FREQUENCY`).
- **Ribbon & Icon Discipline:** `activeMilestone: "M2"` shows 5 groups (`原生增强`, `统计图表`, `衍生图表`, `规范校验`, `交付关于`) and hides `动态交互` (M3) with zero gray placeholders; Excel uses `getImage="GetButtonImage"` and WPS MUST use `getImage="GetImage"` returning `images/<name>.png` (never bare static `image="..."`).
- **Native Enhancement Safety (§5.1):**
  - Y-axis zeroing MUST reject 3D charts, log axes, and 100% stacked charts with `IC-E006`;
  - Bar reverse MUST set `xlCategory.ReversePlotOrder = true` and MUST NEVER set `xlValue.TickLabelPosition = High`; if negative values exist, set `xlCategory.TickLabelPosition = Low`;
  - Trendlines MUST reject 3D & all stacked charts (`IC-E006`) and enforce domain checks (Log $X > 0$, Exp $Y > 0$, Power $X > 0 \land Y > 0$ -> `IC-E011`);
  - Secondary-axis color sync MUST reject charts without a secondary axis (`IC-E006`) and ignore auxiliary roles when picking primary color.
- **Waffle & Panel Object Models (§5.3):** Waffle (`RangeVisual`) defaults to `_InkCraft_Data` (or 2 rows below `UsedRange` if same-sheet — NEVER right of user data to protect row heights) and binds `_InkCraft_Range_<id>`; Panel (`ChartGroup`) locks uniform X/Y axis bounds across all subcharts under a shared `groupId`.

## Review Focus

1. **Y-Axis Zeroing 4-Branch Sign & Eligibility Guard:** 3D charts, 100% stacked charts (`xlColumnStacked100`/`xlBarStacked100`/`xlAreaStacked100`), and log-scale value axes must return `IC-E006`; all-positive sets `MinimumScale = 0`, all-negative prompts/sets `MaximumScale = 0`, mixed-sign and all-zero skip cleanly with informative status without corrupting scales. (Pinned in Task 3)
2. **Trendline Domain & Chart-Type Matrix:** Attempting Exponential trendline with $Y \le 0$, Logarithmic with $X \le 0$, or Power with $X \le 0 \lor Y \le 0$ must fail with `IC-E011` before touching the chart; attempting any trendline on a 2D stacked chart must fail with `IC-E006`, while Error Bars on 2D stacked charts succeed. (Pinned in Task 3)
3. **Bar Reverse Axis Pitfall & Negative-Value Label Collision:** Reversing a 2D bar chart must set `xlCategory.ReversePlotOrder = true`, leave `xlValue.TickLabelPosition` untouched (never `High`), and set `xlCategory.TickLabelPosition = Low (-4134)` whenever any bar value is negative. (Pinned in Task 3)
4. **Waffle Row-Height Protection & Panel Unified Scale Locking:** Waffle same-sheet placement must land at least 2 rows below `UsedRange` (never beside user rows); Panel `ChartGroup` must lock identical global `[YMin, YMax]` and `[XMin, XMax]` across every subchart and preserve `groupId` for rollback/restyle/export. (Pinned in Task 2)
5. **WPS `getImage="GetImage"` Coverage for All 31 M2 Controls:** Every `<button>` and `<menu>` in `src/InkCraft.Wps/ribbon.xml` must use `getImage="GetImage"`, resolve via `resolveWpsControlImage` to `images/<name>.png`, and exist as a valid PNG in `shared/assets/icons/` and `src/InkCraft.Wps/dist/images/`. (Pinned in Task 5)

---

### Task 1: M2 Calculators (Slope & Step) & Shared Decision-Tree Engine

**Files:**
- Create: `shared/test-cases/m2-derived.json`
- Create: `src/InkCraft.Core/Charts/SlopeCalculator.cs`
- Create: `src/InkCraft.Core/Charts/StepCalculator.cs`
- Create: `src/InkCraft.Core/Wizard/DecisionTreeEngine.cs`
- Create: `src/InkCraft.Wps/src/charts/slope.ts`
- Create: `src/InkCraft.Wps/src/charts/step.ts`
- Create: `src/InkCraft.Wps/src/wizard/decisionTreeEngine.ts`
- Test: `tests/InkCraft.Core.Tests/M2CalculatorsAndWizardTests.cs`
- Test: `tests/InkCraft.Wps.Tests/m2CalculatorsAndWizard.test.ts`

**Interfaces:**
- Consumes: `ChartCalculationResult<T>`, `SeriesRoleEntry`, `ErrorCodes`, embedded `shared/decision-tree/decision-tree.json`.
- Produces:
  - C# / TS: `SlopeCalculator.Calculate` / `calculateSlope` (items with `name`, `startValue`, `endValue` -> delta, direction `up|down|flat`, semantic coloring flag).
  - C# / TS: `StepCalculator.Calculate` / `calculateStep` (ordered `x`, `y`, mode `step-after` (`hv`, default) or `step-before` (`vh`) -> expanded `(2n - 1)` coordinate pairs).
  - C# / TS: `DecisionTreeEngine.LoadGoals()` / `getDecisionTreeGoals()` & `recommendCharts(goalId, branchIndex)` returning structured recommendations with required column schemas.

- [ ] **Step 1: Author `shared/test-cases/m2-derived.json` and failing tests (`M2CalculatorsAndWizardTests.cs`, `m2CalculatorsAndWizard.test.ts`)**
- [ ] **Step 2: Run MSTest & Vitest to confirm RED**
- [ ] **Step 3: Implement isomorphic `SlopeCalculator`, `StepCalculator`, and `DecisionTreeEngine` in C# and TS**
- [ ] **Step 4: Run full C# and WPS test suites to verify GREEN and commit**

```bash
git add shared/test-cases/m2-derived.json src/InkCraft.Core/Charts/ src/InkCraft.Core/Wizard/ src/InkCraft.Wps/src/charts/ src/InkCraft.Wps/src/wizard/ tests/InkCraft.Core.Tests/M2CalculatorsAndWizardTests.cs tests/InkCraft.Wps.Tests/m2CalculatorsAndWizard.test.ts
git commit -m "feat(m2): add isomorphic Slope, Step calculators and DecisionTreeEngine"
```

---

### Task 2: Dual-Host M2 Chart Binders (All Remaining 8 Derived Charts -> 17/17 Complete)

**Files:**
- Create: `src/InkCraft.Excel/Engine/ExcelM2ChartBinder.cs`
- Create: `src/InkCraft.Wps/src/engine/wpsM2ChartBinder.ts`
- Modify: `src/InkCraft.Excel/Engine/ExcelChartRefreshEngine.cs`
- Modify: `src/InkCraft.Wps/src/engine/wpsChartRefreshEngine.ts`
- Test: `tests/InkCraft.Wps.Tests/m2ChartEngine.test.ts`

**Interfaces:**
- Consumes: `SlopeCalculator`, `StepCalculator`, existing `BulletCalculator`, `GaugeCalculator`, `MekkoCalculator`, `WaffleCalculator`, `RoseCalculator`, `PanelLayoutCalculator`, `CanvasLayoutEngine`.
- Produces: Dual-host creation (and refresh where single-source tabular) for `slope`, `step`, `bullet`, `gauge`, `waffle` (`RangeVisual` placed in `_InkCraft_Data` or 2 rows below `UsedRange` + `_InkCraft_Range_<id>`), and `panel` (`ChartGroup` grid with unified locked X/Y min/max and shared `groupId`), joining existing `mekko` and `rose`.

- [ ] **Step 1: Write failing tests in `m2ChartEngine.test.ts`** (verify Slope semantic up/down colors, Step `hv` vs `vh` vertex count `2n - 1`, Bullet live `=MAX(0,...)` + `thresholdBand` roles, Gauge 0%/100% clamp + `IC-W001`, Waffle `_InkCraft_Data` & below-`UsedRange` row-height protection + `_InkCraft_Range_<id>`, Panel `ChartGroup` locked global Y-scale across all subcharts).
- [ ] **Step 2: Run Vitest to confirm RED**
- [ ] **Step 3: Implement `ExcelM2ChartBinder.cs` and `wpsM2ChartBinder.ts` and wire into both refresh engines**
- [ ] **Step 4: Run full C# and WPS suites to verify GREEN and commit**

```bash
git add src/InkCraft.Excel/Engine/ src/InkCraft.Wps/src/engine/ tests/InkCraft.Wps.Tests/m2ChartEngine.test.ts
git commit -m "feat(m2): bind Slope, Step, Bullet, Gauge, Waffle, and Panel charts to dual-host engine"
```

---

### Task 3: Dual-Host「原生增强」Full Group (Y-Axis Zero, Bar Reverse, Trend/Error, Secondary Axis Color Sync)

**Files:**
- Create: `src/InkCraft.Core/Native/NativeEnhancementRules.cs`
- Create: `src/InkCraft.Excel/Native/ExcelNativeEnhancementService.cs`
- Create: `src/InkCraft.Wps/src/native/nativeEnhancementRules.ts`
- Create: `src/InkCraft.Wps/src/native/wpsNativeEnhancementService.ts`
- Test: `tests/InkCraft.Core.Tests/M2NativeEnhancementTests.cs`
- Test: `tests/InkCraft.Wps.Tests/m2NativeEnhancement.test.ts`

**Interfaces:**
- Consumes: `ErrorCodes`, `ExcelStyleRollbackManager` / `wpsStyleRollbackManager`, `InkCraftMetadata.SeriesRoles`.
- Produces:
  - `ZeroYAxis(wb, sheet, chartObj, confirmAllNegative)`
  - `ReverseBarCategories(wb, sheet, chartObj)`
  - `ApplyTrendlineOrErrorBar(wb, sheet, chartObj, request)`
  - `SyncSecondaryAxisColor(wb, sheet, chartObj)`

- [ ] **Step 1: Write failing unit & mock-host tests (`M2NativeEnhancementTests.cs`, `m2NativeEnhancement.test.ts`)** covering all Review Focus #1–#3 rules (`IC-E006` for 3D/log/100%-stacked/no-secondary-axis/stacked-trendline, `IC-E011` for Log/Exp/Power domain violations, 4-branch Y-axis sign handling, bar reverse without `TickLabelPositionHigh` + `Low` on negatives, error bars on 2D stacked charts, rollback snapshot capture before every mutation).
- [ ] **Step 2: Run MSTest & Vitest to confirm RED**
- [ ] **Step 3: Implement isomorphic `NativeEnhancementRules` and Excel/WPS services**
- [ ] **Step 4: Run full C# and WPS suites to verify GREEN and commit**

```bash
git add src/InkCraft.Core/Native/ src/InkCraft.Excel/Native/ src/InkCraft.Wps/src/native/ tests/InkCraft.Core.Tests/M2NativeEnhancementTests.cs tests/InkCraft.Wps.Tests/m2NativeEnhancement.test.ts
git commit -m "feat(m2): add 4 native chart enhancement tools with domain/eligibility guards and rollback"
```

---

### Task 4: Interactive「选型向导」UI & Phase 1 Deferred Minor Cleanup

**Files:**
- Create: `src/InkCraft.Excel/Dialogs/ChartWizardDialog.xaml`
- Create: `src/InkCraft.Excel/Dialogs/ChartWizardDialog.xaml.cs`
- Create: `src/InkCraft.Wps/wizard.html`
- Create: `src/InkCraft.Wps/src/wizard.ts`
- Modify: `src/InkCraft.Wps/scripts/build.mjs` (bundle `wizard.ts` and copy `wizard.html`)
- Modify: `src/InkCraft.Core/Diagnostics/RollingFileLogger.cs` (fallback to `.1` archive on rotation)
- Modify: `src/InkCraft.Core/Export/ExportGeometry.cs` (cap DPI <= 1200)
- Modify: `src/InkCraft.Core/Charts/QuadrantCalculator.cs` & `src/InkCraft.Wps/src/charts/quadrant.ts` (validate Custom crosshair NaN/Infinity)
- Modify: `src/InkCraft.Excel/Export/ExcelChartExportService.cs` (empty path guard on `ExportRangeVisual`)
- Modify: `src/InkCraft.Excel/Styling/ExcelStyleRollbackManager.cs` & `src/InkCraft.Wps/src/styling/wpsStyleRollbackManager.ts` (protect `"outlier"` role & canonical `-1` for `MsoTriState`)
- Modify: `src/InkCraft.Wps/src/engine/wpsM1ChartBinder.ts` (read Tornado header names)
- Modify: `shared/test-cases/spc.json` (add true negative-LCL clamping case)

- [ ] **Step 1: Add failing tests for rotated `.1` log fallback, Custom crosshair NaN rejection, DPI cap, and true negative-LCL clamp**
- [ ] **Step 2: Confirm RED**
- [ ] **Step 3: Build WPF `ChartWizardDialog` + WPS `wizard.html`/`wizard.ts` and apply the deferred minor cleanups**
- [ ] **Step 4: Run full C# and WPS suites to verify GREEN and commit**

```bash
git add src/InkCraft.Excel/Dialogs/ src/InkCraft.Wps/wizard.html src/InkCraft.Wps/src/wizard.ts src/InkCraft.Wps/scripts/build.mjs src/InkCraft.Core/ src/InkCraft.Excel/ src/InkCraft.Wps/src/ shared/test-cases/spc.json tests/
git commit -m "feat(m2): add interactive Chart Wizard UI and sweep Phase 1 deferred minors"
```

---

### Task 5: 13 New M2 Ribbon Icons & `activeMilestone: "M2"` Activation (31 Total Icons)

**Files:**
- Modify: `tools/generate-brand-icons.ps1` (add 13 crisp 32×32 PNGs: `zero_y`, `bar_reverse`, `trend_error`, `secondary_color`, `slope`, `step`, `bullet`, `gauge`, `mekko`, `waffle`, `rose`, `panel`, `wizard`)
- Create: `shared/assets/icons/*.png` (13 new icons)
- Modify: `shared/rules/ribbon-config.json` (`activeMilestone: "M2"`, remove stale `ic_btn_poc_inspect`/`ic_menu_poc2`)
- Modify: `src/InkCraft.Excel/Ribbon/Ribbon.xml` & `src/InkCraft.Excel/Ribbon/InkCraftRibbon.cs` (wire `原生增强` 4 buttons, 8 remaining `更多衍生` buttons, `选型向导`, check selection before export SaveFileDialog)
- Modify: `src/InkCraft.Wps/ribbon.xml`, `src/InkCraft.Wps/src/ribbonIcons.ts`, `src/InkCraft.Wps/src/ribbonHandlers.ts` (every control uses `getImage="GetImage"` -> `images/<name>.png`)
- Modify: `src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml` & `src/InkCraft.Wps/taskpane.html` (list all 17 charts + `v0.1.0-m2`)
- Test: `tests/InkCraft.Wps.Tests/m1RibbonAndIcons.test.ts` (upgrade to verify M2 5-group visibility, M3 hidden, and all 31 `getImage="GetImage"` -> `images/*.png` icons!)

- [ ] **Step 1: Update `m1RibbonAndIcons.test.ts` to assert `activeMilestone === 'M2'`, all 5 M2 groups visible, M3 hidden, and >= 30 `getImage="GetImage"` controls backed by real PNGs -> confirm RED**
- [ ] **Step 2: Generate 13 new icons via `tools/generate-brand-icons.ps1` and wire Excel + WPS M2 Ribbon & TaskPane**
- [ ] **Step 3: Run full C# build/MSTest and WPS typecheck/Vitest/build to verify GREEN and commit**

```bash
git add shared/assets/icons/ tools/generate-brand-icons.ps1 shared/rules/ribbon-config.json src/InkCraft.Excel/ src/InkCraft.Wps/ tests/InkCraft.Wps.Tests/m1RibbonAndIcons.test.ts
git commit -m "feat(m2): add 13 M2 Ribbon icons and activate M2 5-group Ribbon across Excel and WPS"
```

---

### Task 6: M2 Live Excel 2024 Verification, Benchmark Upgrade & `InkCraft-Setup-0.1.0-m2.exe`

**Files:**
- Modify: `tests/fixtures/InkCraft_Benchmark.xlsx` (add `M2_全图库与原生增强` sheet built live on Excel 2024: Slope, Step, Bullet, Gauge, Panel `ChartGroup`, Waffle `RangeVisual` + Native Y-axis zeroing, Bar Reverse, Trendline, Secondary Axis Color Sync; strip `<x15ac:absPath .../>`)
- Modify: `installer/InkCraft.iss` (bump `MyAppVersion` to `0.1.0-m2`, verify UTF-8 BOM `EF BB BF`)
- Create: `docs/superpowers/poc-reports/m2-library-and-native-report.md`

- [ ] **Step 1: Run live headless Excel 2024 COM verification for M2 charts & all 4 Native Enhancement actions, visually inspect exported PNG, and strip `absPath` from `InkCraft_Benchmark.xlsx`**
- [ ] **Step 2: Compile `installer/InkCraft.iss` -> `installer/Output/InkCraft-Setup-0.1.0-m2.exe` and verify all 31 WPS icons under `dist/images/`**
- [ ] **Step 3: Run full C# MSTest + WPS Vitest, write `m2-library-and-native-report.md`, and commit**

```bash
git add installer/InkCraft.iss tests/fixtures/InkCraft_Benchmark.xlsx docs/superpowers/poc-reports/m2-library-and-native-report.md
git commit -m "chore(m2): release 0.1.0-m2 with complete 17-chart library, native enhancements, and wizard"
```
