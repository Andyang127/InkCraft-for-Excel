# InkCraft Phase 0B: PoC Batch 2 (`PoC-8` + `PoC-3` + `PoC-2`) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Deliver cross-language (C# + TypeScript) verified algorithms, shared benchmark test cases, and runnable Excel & WPS PoC builders for `PoC-2` (Histogram & Boxplot via auxiliary+classic charts), `PoC-3` (error bars, Value-from-Cells labels, reversed bar axis, `K`/`M` formats), and `PoC-8` (6 high-risk derived charts: Gauge, Bullet, Mekko, Nightingale Rose, Waffle, Small Multiples) so the v0.1.0 chart scope gate can be locked with real dual-host evidence.

**Architecture:** Extend `shared/test-cases/` with canonical JSON test vectors consumed identically by MSTest (`InkCraft.Core.Tests`) and Vitest (`InkCraft.Wps.Tests`) to guarantee `< 1e-9` numerical parity. Implement pure, COM-free statistical and derived-chart matrix calculators in `src/InkCraft.Core/Charts/` and `src/InkCraft.Wps/src/charts/`, then wire thin host rendering adapters (`src/InkCraft.Excel/Poc2/` via Excel COM + `HostCallGuard`, and `src/InkCraft.Wps/src/poc2/` via batched 2D `Range.Value2` WPS JSAPI) exposed behind a PoC Batch 2 Ribbon menu and packaged into `InkCraft-Setup-0.1.0-poc2.exe`.

**Tech Stack:** C# / `.NET Framework 4.8` (`InkCraft.Core`, `InkCraft.Excel`, Excel-DNA 1.8.0, MSTest), TypeScript + Node `v24.16.0` + esbuild + Vitest (`InkCraft.Wps`), Inno Setup 6.7.3 (`ChineseSimplified.isl`, Windows 11 hardened).

**Spec:** [InkCraft · 墨语开发规划与 v0.1.0工程规格说明书.md](../../InkCraft%20·%20墨语开发规划与%20v0.1.0工程规格说明书.md) (`v0.1.0-draft-r7`, §5.1–5.4, §6.3–6.5, §7.2–7.3, §8.1–8.2, §10) and [Excel (2016–365) 与 WPS 表格图表及数据可视化知识库 v1.0.md](../../Excel%20(2016–365)%20与%20WPS%20表格图表及数据可视化知识库%20v1.0.md) (`v1.1`, §1, §5).

---

## Global Constraints

- **PoC-8 Uniform Scope Gate (§1.1, §10):** Any single derived chart that suffers severe rendering degradation on **either** Excel or WPS without a reliable fallback is removed from v0.1.0 prior to freeze, syncing all 6 linked artifacts. Never silently substitute a naive N-point radar chart for Nightingale Rose.
- **Dual-Host Statistical Parity (§5.2, §5.6, §6.3–6.4):** Histogram and Boxplot use auxiliary-range + classic chart combos on **both** hosts (never relying on read-only ChartEx COM APIs). C# and TS outputs must match `shared/test-cases/*.json` within `< 1e-9`.
- **Excel 2016 Compatibility (§6.4, §7.2):** Histogram auxiliary formulas use `COUNTIFS` (never CSE `FREQUENCY()`); no `UNIQUE`/`SORT`/`FILTER` dynamic array formulas. All formulas pass through `SheetNameEscaper`.
- **Derived-Chart Helper Series Protection (§5.4, §7.3):** Every generated chart writes `schemaVersion: 1` metadata (`seriesRoles`: `primary`, `accent`, `transparentSpacer`, `thresholdBand`, `referenceLine`, `outlier`, `labelHelper`) to `ChartObject.ShapeRange.AlternativeText` (Excel) / metadata store without overwriting user alt text.
- **Bar Reverse & Number Format Redlines (§5.1, §5.4):** Bar reverse sets `xlCategory.ReversePlotOrder = True` and keeps `xlValue.TickLabelPosition = xlTickLabelPositionNextToAxis` (never `High`). Pure number formats support `0.0,"K"` and `0.0,,"M"` only (never pure custom `"万"`).
- **Waffle Row-Height Protection (§5.3 #11, §7.2):** Waffle (`RangeVisual`) defaults to `_InkCraft_Data` (or below `UsedRange` + 2 blank rows in same-sheet mode) — never to the right of user data rows. Highlight count `k = floor(pct * 100 + 0.5)`, conditional format strictly `cellValue <= k` (`0%` → 0, `100%` → 100).
- **WPS IPC Batching (§3.1):** All WPS auxiliary range writes use a single 2D `Range.Value2 = matrix` / `Range.Formula = matrix` call — zero cell-by-cell loops.
- **Offline Privacy:** Zero external network calls; `MIT` license.

## Review Focus

1. **Histogram edge boundaries (`n < 2`, `s = 0`, `2 <= n < 5`, floating-point max bin inclusion):** `n = 1` must return `IC-E011`; zero-variance data must collapse to 1 bin with `IC-W001`; `max` must never drop out of the last bin due to IEEE-754 rounding (`+1e-12 * max(1, |max|)`). *(Pinned in Task 2)*
2. **Boxplot `QUARTILE.EXC` small-sample trap (`n < 3`) & Tukey whiskers with/without outliers:** Selecting `QUARTILE.EXC` when any group has `n < 3` must return `IC-E011` (while `QUARTILE.INC` works for `n >= 2`); whiskers must terminate at adjacent in-fence values rather than raw global extremes when outliers exist. *(Pinned in Task 2)*
3. **Gauge needle wrap-around at `0%` / `100%` and out-of-range clamping (`current < min` or `current > max`):** Secondary pie slices must sum to `200`, center needle via `pos = clamp(pct*100 - w/2, 0, 100 - w)` so it never crosses the 3 o'clock / 9 o'clock horizon, clamp out-of-range values with `IC-W001` while displaying raw actual value, and reject `max <= min` or non-ascending thresholds with `IC-E002`. *(Pinned in Task 3)*
4. **Mekko Largest Remainder rounding & zero-width / negative inputs:** 100-row allocation must always sum strictly to `100` rows regardless of fractional remainders; zero-width categories skip with `IC-W001`; negative width/height returns `IC-E002`; zero total width returns `IC-E011`. *(Pinned in Task 3)*
5. **Nightingale Rose true sector geometry (`xlRadarFilled`, 360 vertices) & Waffle boundary rounding (`12.5%` → 13 cells, `0%` → 0, `100%` → 100, `>1` → `IC-E002`):** Rose must produce zero-radius sector separators and `sqrt(v)` default scaling (distinct from N-point radar); Waffle must validate `[0, 1]` bounds and map bottom-left row-major `1..100` coordinates accurately. *(Pinned in Task 3)*

---

## File Structure Overview

- `shared/test-cases/` — Cross-language JSON benchmark vectors (`histogram.json`, `boxplot.json`, `gauge.json`, `bullet.json`, `mekko.json`, `rose.json`, `waffle.json`, `panel.json`).
- `src/InkCraft.Core/Charts/` — Pure `net48` statistical & derived-chart calculators:
  - `ChartCalculationResult.cs` — Unified result with `ErrorCode`, `Warnings[]`, `SeriesRoles[]`.
  - `HistogramCalculator.cs` — Scott/manual bin calculation, `COUNTIFS` formula specs, boundary guards.
  - `BoxplotCalculator.cs` — `QUARTILE.INC` / `QUARTILE.EXC`, Tukey fences, whiskers, outliers, stacked-bar offsets.
  - `GaugeCalculator.cs`, `BulletCalculator.cs`, `MekkoCalculator.cs`, `RoseCalculator.cs`, `WaffleCalculator.cs`, `PanelLayoutCalculator.cs`.
- `src/InkCraft.Wps/src/charts/` — Isomorphic TypeScript calculators mirroring `InkCraft.Core/Charts/`:
  - `types.ts`, `histogram.ts`, `boxplot.ts`, `gauge.ts`, `bullet.ts`, `mekko.ts`, `rose.ts`, `waffle.ts`, `panel.ts`.
- `src/InkCraft.Excel/Poc2/` — Excel COM builders + anti-overwrite aux writer (`ExcelAuxAreaWriter.cs`, `Poc2StatsBuilder.cs`, `Poc3PrimitivesBuilder.cs`, `Poc8DerivedBuilder.cs`) + Ribbon PoC Batch 2 menu hooks in `Ribbon.xml` / `InkCraftRibbon.cs`.
- `src/InkCraft.Wps/src/poc2/` — WPS JSAPI batched aux writer (`wpsAuxWriter.ts`) and PoC Batch 2 chart builders (`poc2StatsBuilder.ts`, `poc3PrimitivesBuilder.ts`, `poc8DerivedBuilder.ts`) wired into `ribbon.xml` / `ribbonHandlers.ts`.
- `tests/InkCraft.Core.Tests/` — MSTest parity tests (`HistogramAndBoxplotTests.cs`, `DerivedChartsCalculatorTests.cs`) + Excel COM smoke/benchmark fixture builder (`tests/fixtures/InkCraft_Benchmark.xlsx`).
- `tests/InkCraft.Wps.Tests/` — Vitest parity tests (`statsParity.test.ts`, `derivedParity.test.ts`, `wpsPoc2Builders.test.ts`).
- `docs/superpowers/poc-reports/poc-batch2-report.md` — Dual-host PoC Batch 2 gate evidence & freeze readiness table.

---

### Task 1: Shared Benchmark Test Cases (`shared/test-cases/*.json`) & Unified Calculation Result Contracts

**Files:**
- Create: `shared/test-cases/histogram.json`
- Create: `shared/test-cases/boxplot.json`
- Create: `shared/test-cases/gauge.json`
- Create: `shared/test-cases/bullet.json`
- Create: `shared/test-cases/mekko.json`
- Create: `shared/test-cases/rose.json`
- Create: `shared/test-cases/waffle.json`
- Create: `shared/test-cases/panel.json`
- Create: `src/InkCraft.Core/Charts/ChartCalculationResult.cs`
- Create: `src/InkCraft.Wps/src/charts/types.ts`
- Modify: `tests/InkCraft.Core.Tests/SharedContractsTests.cs`

**Interfaces:**
- Produces:
  - 8 JSON benchmark fixture files under `shared/test-cases/` covering happy paths, Review Focus edge cases, and error/warning codes (`IC-E002`, `IC-E011`, `IC-W001`).
  - C# `ChartCalculationResult<T>` (`Success`, `Value`, `ErrorCode`, `ErrorMessage`, `Warnings`, `SeriesRoles`) and matching TS `ChartCalculationResult<T>`.

- [ ] **Step 1: Write failing contract test asserting all 8 `shared/test-cases/*.json` files exist and parse with `schemaVersion == 1` and non-empty `cases`**

Add `SharedTestCases_ExistAndParseCleanly` to `tests/InkCraft.Core.Tests/SharedContractsTests.cs`.

- [ ] **Step 2: Run test to verify RED**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --no-restore --filter "FullyQualifiedName~SharedTestCases"`
Expected: FAIL (missing `shared/test-cases/` files).

- [ ] **Step 3: Author all 8 `shared/test-cases/*.json` benchmark files and create `ChartCalculationResult.cs` + `src/InkCraft.Wps/src/charts/types.ts`**

Include exact analytically verified golden expectations:
- `histogram.json`: normal 20-point dataset (Scott $h = 3.49 s / n^{1/3}$), manual `binWidth`, manual `binCount`, `n = 1` → `IC-E011`, `s = 0` → single bin + `IC-W001`, `n = 4` → 4 bins + `IC-W001`, IEEE-754 boundary `max` inclusion.
- `boxplot.json`: `QUARTILE.INC` & `QUARTILE.EXC` multi-group datasets with outliers (exact $Q_1, \text{Median}, Q_3, \text{Mean}, \text{WhiskerLow}, \text{WhiskerHigh}, \text{Outliers}$), `n = 2` with `EXC` → `IC-E011`, `n = 2` with `INC` → valid, `n = 1` → `IC-E011`.
- `gauge.json`: `0%`, `50%`, `100%` (sum = `200`, `w = 2`, centered `pos`), 3-band (2 cutpoints), 5-band (4 cutpoints), `current > max` clamped + `IC-W001`, `max <= min` → `IC-E002`, non-ascending thresholds → `IC-E002`.
- `bullet.json`: single & multi-KPI with cumulative `[60, 80, 100]` → incremental `[60, 20, 20]`, non-ascending thresholds → `IC-E002`.
- `mekko.json`: unnormalized widths `[1, 1, 1]` → Largest Remainder `[34, 33, 33]` (sum = 100), zero-width row skipped + `IC-W001`, negative width/height → `IC-E002`, all-zero width → `IC-E011`.
- `rose.json`: 4-category & 12-month datasets, `area` mode ($r = \sqrt{v}$) vs `radius` mode ($r = v$), 360 vertices with zero-radius sector dividers, negative value → `IC-E002`, all-zero → `IC-E011`.
- `waffle.json`: `0.0` → 0, `0.125` → 13, `1.0` → 100, bottom-left `(row=9, col=0) == 1`, top-right `(row=0, col=9) == 100`, `1.2` or `-0.1` → `IC-E002`.
- `panel.json`: 1–9 series grid `cols = min(3, ceil(sqrt(k)))`, unified global X/Y min/max.

- [ ] **Step 4: Run tests to verify GREEN and commit**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --no-restore --filter "FullyQualifiedName~SharedContractsTests"`
Expected: PASS.
Commit: `feat(shared): add Phase 0B benchmark test cases and calculation result types`

---

### Task 2: Isomorphic Statistical Calculators (`PoC-2`: Histogram & Boxplot) in C# & TypeScript

**Files:**
- Create: `src/InkCraft.Core/Charts/HistogramCalculator.cs`
- Create: `src/InkCraft.Core/Charts/BoxplotCalculator.cs`
- Create: `src/InkCraft.Wps/src/charts/histogram.ts`
- Create: `src/InkCraft.Wps/src/charts/boxplot.ts`
- Create: `tests/InkCraft.Core.Tests/HistogramAndBoxplotTests.cs`
- Create: `tests/InkCraft.Wps.Tests/statsParity.test.ts`

**Interfaces:**
- Consumes: `ChartCalculationResult<T>`, `ErrorCodes`, `SheetNameEscaper`, `shared/test-cases/histogram.json`, `shared/test-cases/boxplot.json`.
- Produces:
  - `ChartCalculationResult<HistogramPlan> HistogramCalculator.Calculate(IReadOnlyList<double> values, HistogramOptions options)` (produces bin edges, exact `COUNTIFS` formula strings for Excel 2016 compatibility, counts, `SeriesRoles`)
  - `ChartCalculationResult<BoxplotPlan> BoxplotCalculator.Calculate(IReadOnlyList<BoxplotGroupInput> groups, BoxplotOptions options)` (produces five-number summary, mean, Tukey whiskers, outliers, stacked-column base/lowerBox/upperBox + error-bar lengths, `SeriesRoles`)
  - Identical TS functions `calculateHistogram` and `calculateBoxplot` in `src/InkCraft.Wps/src/charts/`.

- [ ] **Step 1: Write failing parity tests in both MSTest (`HistogramAndBoxplotTests.cs`) and Vitest (`statsParity.test.ts`) loading `shared/test-cases/histogram.json` & `boxplot.json` (Review Focus #1 & #2)**

Assert every golden case within tolerance `1e-9`, including `COUNTIFS` formula emission (asserting zero occurrences of `FREQUENCY`), `QUARTILE.EXC` `n < 3` → `IC-E011`, and outlier-trimmed Tukey whiskers.

- [ ] **Step 2: Run MSTest and Vitest to verify RED**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --no-restore --filter "FullyQualifiedName~HistogramAndBoxplotTests"` and `npm --prefix src/InkCraft.Wps test -- statsParity.test.ts`
Expected: FAIL (calculators not yet implemented).

- [ ] **Step 3: Implement C# (`HistogramCalculator.cs`, `BoxplotCalculator.cs`) and TS (`histogram.ts`, `boxplot.ts`)**

Use exact `STDEV.S` ($n - 1$ denominator), Scott $h = 3.49 \cdot s / n^{1/3}$, upper bound tolerance $+10^{-12} \cdot \max(1, |\max|)$, Excel-exact `QUARTILE.INC` ($p(n-1)$ linear interpolation) and `QUARTILE.EXC` ($p(n+1) - 1$ linear interpolation).

- [ ] **Step 4: Run full C# and TS test suites to verify GREEN and commit**

Run: `dotnet test InkCraft.sln --no-restore && npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS (0 failures, `< 1e-9` parity on both hosts).
Commit: `feat(charts): implement isomorphic Histogram and Boxplot calculators with cross-host parity tests`

---

### Task 3: Isomorphic High-Risk Derived Chart Calculators (`PoC-8`: Gauge, Bullet, Mekko, Rose, Waffle, Panel) in C# & TypeScript

**Files:**
- Create: `src/InkCraft.Core/Charts/GaugeCalculator.cs`
- Create: `src/InkCraft.Core/Charts/BulletCalculator.cs`
- Create: `src/InkCraft.Core/Charts/MekkoCalculator.cs`
- Create: `src/InkCraft.Core/Charts/RoseCalculator.cs`
- Create: `src/InkCraft.Core/Charts/WaffleCalculator.cs`
- Create: `src/InkCraft.Core/Charts/PanelLayoutCalculator.cs`
- Create: `src/InkCraft.Wps/src/charts/gauge.ts`
- Create: `src/InkCraft.Wps/src/charts/bullet.ts`
- Create: `src/InkCraft.Wps/src/charts/mekko.ts`
- Create: `src/InkCraft.Wps/src/charts/rose.ts`
- Create: `src/InkCraft.Wps/src/charts/waffle.ts`
- Create: `src/InkCraft.Wps/src/charts/panel.ts`
- Create: `tests/InkCraft.Core.Tests/DerivedChartsCalculatorTests.cs`
- Create: `tests/InkCraft.Wps.Tests/derivedParity.test.ts`

**Interfaces:**
- Consumes: `ChartCalculationResult<T>`, `ErrorCodes`, `shared/test-cases/{gauge,bullet,mekko,rose,waffle,panel}.json`.
- Produces:
  - 6 pure C# calculators + 6 isomorphic TS calculators producing exact auxiliary table matrices, axis bounds, `seriesRoles`, and error/warning codes (`IC-E002`, `IC-E011`, `IC-W001`).

- [ ] **Step 1: Write failing parity tests in `DerivedChartsCalculatorTests.cs` and `derivedParity.test.ts` loading all 6 JSON fixtures (Review Focus #3, #4, #5)**

- [ ] **Step 2: Run MSTest and Vitest to verify RED**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --no-restore --filter "FullyQualifiedName~DerivedChartsCalculatorTests"` and `npm --prefix src/InkCraft.Wps test -- derivedParity.test.ts`
Expected: FAIL.

- [ ] **Step 3: Implement all 6 C# calculators and 6 isomorphic TS calculators**

Pin exact spec math:
- Gauge: donut bottom half = 50% (`transparentSpacer`), secondary pie total = `200`, `firstSliceAngle = 270`, `pos = clamp(pct*100 - w/2, 0, 100 - w)`, `slices = [pos, w, 200 - pos - w]`.
- Bullet: cumulative thresholds → incremental band widths; `seriesRoles` marks bands as `thresholdBand`, actual as `primary`, target as `referenceLine`.
- Mekko: Largest Remainder allocation strictly summing to `100` rows; expands into `100 × (1 + activeCategoryCount)` stacked-area matrix.
- Rose: `360` angular points (`verticesPerSector = floor(360 / n)` with 1 zero-radius divider vertex between sectors so `xlRadarFilled` draws crisp circular wedges, never N-point polygons); default `r = sqrt(v)`.
- Waffle: `10 × 10` matrix with `(row=9, col=0) = 1` ascending left-to-right bottom-to-top to `(row=0, col=9) = 100`; `highlightCount = floor(pct * 100 + 0.5)`.
- Panel: `cols = min(3, ceil(sqrt(k)))`, `rows = ceil(k / cols)`, unified global `[xMin, xMax]` and `[yMin, yMax]`, per-subplot rect coordinates (`left, top, width, height`) and `groupId`.

- [ ] **Step 4: Run full C# and TS suites to verify GREEN and commit**

Run: `dotnet test InkCraft.sln --no-restore && npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS (all parity tests green within `1e-9`).
Commit: `feat(charts): implement isomorphic PoC-8 derived chart calculators (Gauge, Bullet, Mekko, Rose, Waffle, Panel)`

---

### Task 4: Excel PoC Batch 2 Builders (`PoC-2` + `PoC-3` + `PoC-8`), Aux Writer & Live Excel Verification

**Files:**
- Create: `src/InkCraft.Excel/Poc2/ExcelAuxAreaWriter.cs`
- Create: `src/InkCraft.Excel/Poc2/Poc2StatsBuilder.cs`
- Create: `src/InkCraft.Excel/Poc2/Poc3PrimitivesBuilder.cs`
- Create: `src/InkCraft.Excel/Poc2/Poc8DerivedBuilder.cs`
- Modify: `src/InkCraft.Excel/Ribbon/Ribbon.xml`
- Modify: `src/InkCraft.Excel/Ribbon/InkCraftRibbon.cs`
- Modify: `shared/rules/ribbon-config.json`
- Modify: `tests/InkCraft.Core.Tests/SharedContractsTests.cs`

**Interfaces:**
- Consumes: All Task 2 & Task 3 calculators, `HostCallGuard`, `ExcelHostStateController`, `SheetNameEscaper`, `MetadataEnvelope`, `shared/rules/themes.json`.
- Produces:
  - Excel Ribbon PoC Batch 2 menu (`PoC-2 统计验证`, `PoC-3 原语验证`, `PoC-8 衍生验证`) that creates a self-contained PoC demo sheet or plots from user selection, writes anti-overwrite aux zones + `ShapeRange.AlternativeText` metadata + `seriesRoles`, and generates `tests/fixtures/InkCraft_Benchmark.xlsx` via a headless COM verification harness.

- [ ] **Step 1: Add PoC Batch 2 Ribbon buttons to `ribbon-config.json` (mounted inside existing 6 groups at `milestone: "POC1"` so the 6×4-char group-label invariant stays intact) & `Ribbon.xml` (using only COM-verified `imageMso` icons) and verify `SharedContractsTests` stays green**

- [ ] **Step 2: Implement `ExcelAuxAreaWriter.cs`, `Poc2StatsBuilder.cs`, `Poc3PrimitivesBuilder.cs`, `Poc8DerivedBuilder.cs` and wire callbacks in `InkCraftRibbon.cs`**

- `ExcelAuxAreaWriter`: scans target block + 1-cell border for occupied cells (`Value`, `HasFormula`, `MergeCells`, `ListObject`), shifts right by 2 cols (max 20 attempts, else `IC-E008`), writes `#F2F2F2` banner `[墨语辅助区 | ID: ... | 图表类型 | 实时公式/静态快照 | 请勿手动修改结构]`, supports `_InkCraft_Data` dedicated sheet for Waffle.
- `Poc2StatsBuilder`: builds Histogram (`COUNTIFS` + zero-gap `xlColumnClustered`) and Boxplot (stacked column `transparentSpacer` + lower/upper boxes + error bars + median/mean/outlier scatter).
- `Poc3PrimitivesBuilder`: builds Dumbbell & Lollipop (Scatter + range-ref custom error bars + Value-from-Cells `labelHelper`), Bar reverse (`xlCategory.ReversePlotOrder = True` keeping `xlValue` at `NextToAxis`), and `0.0,"K"` / `0.0,,"M"` axis number format test.
- `Poc8DerivedBuilder`: builds all 6 high-risk charts (Gauge, Bullet, Mekko, 360-pt `xlRadarFilled` Rose, Waffle `RangeVisual` in `_InkCraft_Data` with `_InkCraft_Range_<id>` & `<= k` conditional format, and Panel `ChartGroup` with unified axes & `groupId`).

- [ ] **Step 3: Build `InkCraft.sln -c Release`, run all MSTest tests, and run headless live Excel 2024 COM smoke script generating `tests/fixtures/InkCraft_Benchmark.xlsx`**

Run a PowerShell Excel COM harness (only when no conflicting user edit lock; opens headless Excel instance, loads `InkCraft-AddIn64.xll` or drives the builder methods, verifies every PoC-2/3/8 chart creates cleanly without COM errors, records `ShapeRange.AlternativeText` metadata & chart series counts, saves `tests/fixtures/InkCraft_Benchmark.xlsx`, and quits cleanly).

- [ ] **Step 4: Commit**

```bash
git add shared/rules/ribbon-config.json src/InkCraft.Excel/ tests/InkCraft.Core.Tests/ tests/fixtures/InkCraft_Benchmark.xlsx
git commit -m "feat(excel): add PoC Batch 2 builders (PoC-2/3/8), aux writer and live Excel benchmark workbook"
```

---

### Task 5: WPS PoC Batch 2 Builders (`PoC-2` + `PoC-3` + `PoC-8`) & Batched IPC Unit Tests

**Files:**
- Create: `src/InkCraft.Wps/src/poc2/wpsAuxWriter.ts`
- Create: `src/InkCraft.Wps/src/poc2/poc2StatsBuilder.ts`
- Create: `src/InkCraft.Wps/src/poc2/poc3PrimitivesBuilder.ts`
- Create: `src/InkCraft.Wps/src/poc2/poc8DerivedBuilder.ts`
- Create: `tests/InkCraft.Wps.Tests/wpsPoc2Builders.test.ts`
- Modify: `src/InkCraft.Wps/ribbon.xml`
- Modify: `src/InkCraft.Wps/src/ribbonHandlers.ts`

**Interfaces:**
- Consumes: Task 2 & Task 3 TS calculators (`src/InkCraft.Wps/src/charts/`), `wpsBatchAdapter.ts`, `ribbon-config.json`.
- Produces:
  - Batched 2D `Range.Value2` / `Range.Formula` auxiliary writer (`wpsAuxWriter.ts`) with anti-overwrite probe and `_InkCraft_Data` creation for Waffle.
  - WPS JSAPI builders for PoC-2 (Histogram, Boxplot), PoC-3 (error-bar range-ref probe with automatic fallback to `referenceLine` helper series + `K`/`M` format + bar reverse), and all 6 PoC-8 derived charts (Gauge, Bullet, Mekko, 360-pt `xlRadarFilled` Rose, Waffle `RangeVisual`, Panel `ChartGroup`).

- [ ] **Step 1: Write failing Vitest tests in `tests/InkCraft.Wps.Tests/wpsPoc2Builders.test.ts`**

Verify with a strict mock WPS host:
- `wpsAuxWriter` writes an entire 100-row Mekko matrix in a **single** `Value2` assignment (0 cell-by-cell calls) and shifts right by 2 columns when target cells are occupied.
- `poc3PrimitivesBuilder` automatically falls back to `referenceLine` helper series and appends `"wpsStaticOrHelperErrorBar"` to `degradedFlags` if custom range-ref error-bar COM call throws.
- `poc8DerivedBuilder` writes Waffle into `_InkCraft_Data` (never to the right of user data rows) and registers `_InkCraft_Range_<id>`.

- [ ] **Step 2: Run Vitest to verify RED**

Run: `npm --prefix src/InkCraft.Wps test -- wpsPoc2Builders.test.ts`
Expected: FAIL.

- [ ] **Step 3: Implement `wpsAuxWriter.ts`, `poc2StatsBuilder.ts`, `poc3PrimitivesBuilder.ts`, `poc8DerivedBuilder.ts` and expose PoC Batch 2 menu in `ribbon.xml` & `ribbonHandlers.ts`**

- [ ] **Step 4: Run `typecheck`, full Vitest suite, and `npm run build` to verify GREEN, then commit**

Run: `npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test && npm --prefix src/InkCraft.Wps run build`
Expected: PASS (0 TS errors, all Vitest green, `dist/` updated).
Commit: `feat(wps): add PoC Batch 2 JSAPI builders (PoC-2/3/8) with batched aux writer and fallback probes`

---

### Task 6: Package `InkCraft-Setup-0.1.0-poc2.exe` & Author PoC Batch 2 Gate Report (`poc-batch2-report.md`)

**Files:**
- Modify: `installer/InkCraft.iss` (bump `MyAppVersion` to `0.1.0-poc2` so live upgrade from `0.1.0-poc1` → `0.1.0-poc2` is also exercised!)
- Create: `docs/superpowers/poc-reports/poc-batch2-report.md`

**Interfaces:**
- Consumes: Built `InkCraft-AddIn.xll`, `InkCraft-AddIn64.xll`, `src/InkCraft.Wps/dist/`, `InkCraft.InstallerCli.exe`.
- Produces:
  - `installer/Output/InkCraft-Setup-0.1.0-poc2.exe` compiled cleanly with Inno Setup 6.7.3.
  - `docs/superpowers/poc-reports/poc-batch2-report.md` containing full automated parity test evidence, live Excel 2024 COM render results, and a crisp per-chart PoC-8 dual-host (Excel vs WPS) Pass/Degrade/Drop gate matrix.

- [ ] **Step 1: Bump `installer/InkCraft.iss` to `0.1.0-poc2` (preserving UTF-8 BOM) and compile full solution + installer**

Run: `dotnet build InkCraft.sln -c Release && dotnet test InkCraft.sln -c Release --no-build && npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test && npm --prefix src/InkCraft.Wps run build && & 'C:\Program Files (x86)\Inno Setup 6\ISCC.exe' installer\InkCraft.iss`
Expected: Exit 0 across all commands; `installer\Output\InkCraft-Setup-0.1.0-poc2.exe` generated.

- [ ] **Step 2: Author `docs/superpowers/poc-reports/poc-batch2-report.md` with fresh automated + live Excel COM results and interactive WPS verification matrix**

- [ ] **Step 3: Commit**

```bash
git add installer/InkCraft.iss docs/superpowers/poc-reports/poc-batch2-report.md
git commit -m "chore(poc2): build 0.1.0-poc2 installer and publish PoC Batch 2 gate report"
```
