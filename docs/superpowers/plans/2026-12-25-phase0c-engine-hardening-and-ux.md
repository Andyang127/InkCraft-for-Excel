# InkCraft Phase 0C: Publication Styling, Zero-Overlap Layout, Live Linkage, Data-Resilience & Interactive TaskPane Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Upgrade InkCraft from static PoC probes into a production-ready dual-host (Excel 2016–365 + WPS) engine with 3-theme role-aware styling, collision-free canvas layout, L1/L2/L3 live data linkage, transactional row-add/delete/dirty-data refresh resilience, and a three-state interactive TaskPane (WPF + WPS WebView), packaged as `InkCraft-Setup-0.1.0-poc3.exe`.

**Architecture:** Build pure, COM-free core modules identically in C# (`src/InkCraft.Core/{Data,Layout,Styling}/`) and TypeScript (`src/InkCraft.Wps/src/{data,layout,styling}/`) validated by shared JSON test vectors (`shared/test-cases/data-resilience.json` + `shared/rules/{themes,layout-presets}.json`). Layer thin host engines (`ExcelTransactionalAuxManager`, `ExcelChartRefreshEngine`, `ChartStatePreserver`, and WPS 2D-batched equivalents) underneath a unified three-state interactive side TaskPane (WPF + WPS HTML/TS), preserving `schemaVersion: 1` `<!--INKCRAFT:{...}-->` cross-host metadata compatibility and full `HostCallGuard` protection.

**Tech Stack:** C# / `.NET Framework 4.8` (`InkCraft.Core`, `InkCraft.Excel`, Excel-DNA 1.8.0, WPF, MSTest), TypeScript + Node `v24.16.0` + esbuild + Vitest (`InkCraft.Wps`), Inno Setup 6.7.3 (`ChineseSimplified.isl`, Win11 hardened, UTF-8 BOM).

**Spec:** [InkCraft · 墨语开发规划与 v0.1.0工程规格说明书.md](../../InkCraft%20·%20墨语开发规划与%20v0.1.0工程规格说明书.md) (`v0.1.0-draft-r7`, §5.1–5.6, §6.2–6.5, §7.2–7.4, §8.1–8.2) and [Excel (2016–365) 与 WPS 表格图表及数据可视化知识库 v1.0.md](../../Excel%20(2016–365)%20与%20WPS%20表格图表及数据可视化知识库%20v1.0.md) (`v1.1`).

---

## Global Constraints

- **Branch & Merge Hygiene:** Merge completed `phase0b-poc-batch2` into `main` first (or branch `phase0c-engine-hardening` from `main` after merge); never commit Phase 0C work directly to `main`.
- **Excel 2016 & WPS Formula Compatibility (§6.4, §7.2):** Live formulas use standard Excel 2016 functions only (`COUNTIFS`, `MAX`, `MIN`, `AVERAGE`, `QUARTILE.INC`, `MEDIAN`, `IF`, `INDEX`, `MATCH`) — never CSE `FREQUENCY()` or 365-only dynamic array formulas (`UNIQUE`/`SORT`/`FILTER`). Every formula sheet reference passes through `SheetNameEscaper` (`'Sheet'!Range`).
- **Cross-Host Metadata Compatibility (§7.3):** Both Excel and WPS read/write `<!--INKCRAFT:{...}-->` (`schemaVersion: 1`, HTML-escaped `<`, `>`, `&`). Newly added fields (`sourceFingerprint`, `sourceRows`, `sourceCols`, `themeId`, `canvasPreset`) are optional with safe defaults so `v0.1.0-poc2` charts remain 100% readable.
- **Role-Aware Restyling Protection (§5.4, §7.3):** Restyling/theme switching MUST inspect `seriesRoles` and never paint `transparentSpacer`, overwrite `thresholdBand` semantic colors, or make `labelHelper`/`referenceLine` markers visible.
- **Zero Data Destruction & Transactional Aux (§7.2.3):** Never overwrite occupied cells (`Value2`, `HasFormula`, `MergeCells`, `ListObjects`). On refresh expansion, allocate new block and rebind series BEFORE clearing old block; on shrinkage, rebind series BEFORE clearing trailing rows. Never destroy an existing valid chart if new source data is degenerate (`n < 2`, all-empty, merged cells) — abort cleanly with `IC-E*` and leave the existing chart intact.
- **User Layout & Title Fidelity:** Refreshing or restyling MUST preserve user-adjusted `Left`/`Top`/`Width`/`Height`, user-edited custom titles, and non-InkCraft `AlternativeText`.
- **WPS IPC Batching & Host Safety (§3.1, §6.2):** All WPS data reads/writes use single 2D `Range.Value2` / `Range.Formula` calls; passive TaskPane sync never reads `Value2` over IPC; Excel UI-thread polling uses `HostCallGuard.TryExecuteNonBlocking`; write actions use `HostCallGuard.Execute(..., suspendHostUi: true)` (Excel) and reentrancy locks (WPS).
- **Offline Privacy & Safety:** Zero network requests; strip Excel `x15ac:absPath` from committed `.xlsx` fixtures; never force-kill user `EXCEL.EXE` or `et.exe`.

## Review Focus

1. **Refresh Shrinkage Ghost Points & Dynamic Series Removal:** When source rows shrink from 10 to 4 (or Boxplot outliers drop from 2 to 0), series bindings MUST shrink BEFORE old trailing aux cells are cleared, trailing cells MUST be cleared cleanly, and removed outlier series MUST be deleted without COM index-out-of-range or leaving dangling `seriesRoles` entries. *(Pinned in Tasks 2, 3, 5)*
2. **Refresh Expansion Collision & Atomic Rollback:** When source rows grow (+5 rows) and the cells directly below the existing aux block are occupied by a user formula returning `""` or a `ListObject`, `TransactionalAuxManager` MUST NOT overwrite them — it MUST relocate atomically (or migrate to `_InkCraft_Data`), rebind all series/error bars, and only then clear the old aux block; if rebind throws, the old aux block MUST remain intact. *(Pinned in Tasks 2, 5)*
3. **Dirty Data & Degenerate Input Non-Destruction:** When a user deletes rows down to `n = 1`, injects `#N/A` / `#DIV/0!` / text strings into a numeric column, or introduces merged cells, `DataSanitizer` + `RefreshEngine` MUST return the exact error/warning code (`IC-E003`, `IC-E011`, `IC-W001`), skip invalid rows safely where spec allows, and NEVER corrupt or wipe the previously working chart when refresh aborts. *(Pinned in Tasks 1, 5)*
4. **Boxplot Negative-`Q1` Baseline Alignment:** When any Boxplot group has `Q1 < 0` (e.g., `[-20, -10, -5, 0, 5]`), stacked columns MUST shift by a uniform `baselineOffset <= min(whiskerLow, Q1)` with `BaseSpacer = Q1 - baselineOffset >= 0` (or axis offset documented/verified) so positive `LowerBoxHeight`/`UpperBoxHeight` never detach from `Q1` across the zero axis. *(Pinned in Task 3)*
5. **Cross-Host Theme Switching Role Integrity & State Preservation:** Switching a Gauge, Bullet, Dumbbell, or Boxplot between `ink_blue_orange`, `academic_okabe`, and `business_slate` MUST recolor only `primary`/`accent`/`outlier` series while keeping `transparentSpacer` invisible, `thresholdBand` semantic colors intact, `labelHelper` markers hidden, and preserving the user's manual chart `Left/Top/Width/Height` and custom title. *(Pinned in Tasks 3, 4, 5)*

---

## File Structure Overview

- `shared/rules/layout-presets.json` — Canonical canvas size presets (`standard_report`, `ppt_widescreen`, `word_a4_half`, `dashboard_card`) and gutter rules.
- `shared/test-cases/data-resilience.json` — Cross-language benchmark vectors for `DataSanitizer`, `DynamicRangeExpander`, `CanvasLayoutEngine`, `AuxResizePlanner`, and negative-`Q1` Boxplot.
- `src/InkCraft.Core/`:
  - `Metadata/InkCraftMetadata.cs` — Backward-compatible optional fields (`SourceFingerprint`, `SourceRows`, `SourceCols`, `ThemeId`, `CanvasPreset`).
  - `Data/DataSanitizer.cs` — Dirty-value filtering (`#N/A`, `#DIV/0!`, text, blanks, hidden rows), health diagnostics, deterministic FNV-1a/SHA-256 fingerprint.
  - `Data/DynamicRangeExpander.cs` — Contiguous row/column expansion & shrinkage detection avoiding disconnected footer notes.
  - `Layout/CanvasLayoutEngine.cs` — Collision-free rectangle allocator & multi-chart grid planner.
  - `Layout/AuxResizePlanner.cs` — Pure transactional aux resize decision engine (`InPlace`, `GrowInPlace`, `ShrinkAndClearTail`, `Relocate`, `FailInsufficientSpace`).
  - `Styling/ThemeRegistry.cs` — Single source of truth loader for `shared/rules/themes.json` & `layout-presets.json`.
  - `Charts/BoxplotCalculator.cs` — Adds `BaselineOffset` shift for negative `Q1 < 0`.
- `src/InkCraft.Wps/src/`:
  - `data/{dataSanitizer,dynamicRangeExpander}.ts` — Isomorphic TS mirrors.
  - `layout/{canvasLayoutEngine,auxResizePlanner}.ts` — Isomorphic TS mirrors.
  - `styling/{themeRegistry,wpsChartThemeStyler}.ts` — 3-theme loader + role-aware restyler.
  - `engine/{wpsTransactionalAuxManager,wpsChartStatePreserver,wpsChartRefreshEngine,wpsChartAudit}.ts` — Batched WPS refresh, state preserver, and 6-rule native chart auditor.
  - `taskpane.ts` + `taskpane.html` — Three-state interactive WPS TaskPane (Data Selection / InkCraft Chart / Native Chart Audit).
- `src/InkCraft.Excel/`:
  - `Styling/ExcelChartThemeStyler.cs` — Upgraded to consume `ThemeRegistry` + role-aware `RestyleChart(...)` + 4-tier typography + Mekko callouts + Waffle linked-picture helper.
  - `Engine/{ExcelTransactionalAuxManager,ExcelChartStatePreserver,ExcelListObjectResolver,ExcelChartRefreshEngine,ExcelChartAudit}.cs` — Live L1/L2/L3 refresh, atomic aux resize/relocate, state preservation, and 6-rule native chart auditor.
  - `TaskPane/{PocTaskPaneControl.xaml,PocTaskPaneControl.xaml.cs,PocTaskPaneHost.cs}` — Upgraded into the three-state WPF TaskPane (Selection Preview & Generate / InkCraft Dirty-Refresh & Theme Switcher / Native 6-Rule Audit & Polish).
- `tests/`:
  - `InkCraft.Core.Tests/{DataResilienceTests,LayoutAndAuxResizeTests,ThemeAndRestyleTests,LiveExcelRefreshE2ETests}.cs`
  - `InkCraft.Wps.Tests/{dataResilienceParity,layoutAndAuxResizeParity,wpsRefreshEngine,wpsTaskPaneState}.test.ts`
  - `fixtures/InkCraft_Benchmark.xlsx` — Regenerated sanitized benchmark proving all 3 themes, live L2 formulas, negative-`Q1` Boxplot, and dynamic add/delete refresh.

---

### Task 1: Metadata Extensions, `DataSanitizer` & `DynamicRangeExpander` (Isomorphic C# + TS)

**Files:**
- Create: `shared/test-cases/data-resilience.json`
- Modify: `src/InkCraft.Core/Metadata/InkCraftMetadata.cs`
- Modify: `src/InkCraft.Wps/src/poc2/wpsAuxWriter.ts`
- Create: `src/InkCraft.Core/Data/DataSanitizer.cs`
- Create: `src/InkCraft.Core/Data/DynamicRangeExpander.cs`
- Create: `src/InkCraft.Wps/src/data/dataSanitizer.ts`
- Create: `src/InkCraft.Wps/src/data/dynamicRangeExpander.ts`
- Create: `tests/InkCraft.Core.Tests/DataResilienceTests.cs`
- Create: `tests/InkCraft.Wps.Tests/dataResilienceParity.test.ts`

**Interfaces:**
- Consumes: `ErrorCodes`, `ChartWarning`, `InkCraftMetadata`, `WpsMetadataPayload`.
- Produces:
  - `InkCraftMetadata` / `WpsMetadataPayload` optional properties: `sourceFingerprint?: string`, `sourceRows?: number`, `sourceCols?: number`, `themeId?: string`, `canvasPreset?: string`.
  - `SanitizedTableResult DataSanitizer.Sanitize(object?[,] rawGrid, SanitizeOptions options)` (C#) & `sanitizeTable(rawGrid: unknown[][], options?: SanitizeOptions): SanitizedTableResult` (TS) — returns `Headers`, `CleanRows`, `DroppedRowIndices`, `ErrorCellCount`, `TextInNumericCount`, `Warnings[]`, `ErrorCode?`, and deterministic `Fingerprint` (identical hex string in C# and TS!).
  - `RangeChangePlan DynamicRangeExpander.Detect(GridRect previous, object?[,] probeWindow, int probeTopRow, int probeLeftCol)` (C#) & `detectRangeChange(...)` (TS) — returns `Status` (`Unchanged | Expanded | Shrunk | EmptyDegenerate`), `NewRect`, `AddedRows`, `RemovedRows`.

- [ ] **Step 1: Author `shared/test-cases/data-resilience.json` and write RED tests in `DataResilienceTests.cs` & `dataResilienceParity.test.ts` (Review Focus #3)**

Include golden cases:
- Trailing blank rows stripped cleanly; mid-table blank row dropped with `IC-W001`.
- Formula error strings (`#N/A`, `#DIV/0!`, `#VALUE!`) and stray text in numeric column counted, filtered with `IC-W001`, or failing with `IC-E011` when clean rows `< minRows`.
- Identical C# and TS `Fingerprint` hex output for identical matrices, changing when any single cell value or row count changes.
- `DynamicRangeExpander`: contiguous +4 row expansion detected; disconnected footer note separated by 1 blank row NOT absorbed; -3 row tail deletion detected as `Shrunk`; all-empty detected as `EmptyDegenerate`.
- Backward-compatible deserialization of old `v0.1.0-poc2` metadata JSON (missing `sourceFingerprint`/`themeId`).

- [ ] **Step 2: Run MSTest and Vitest to verify RED**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --no-restore --filter "FullyQualifiedName~DataResilienceTests"` and `npm --prefix src/InkCraft.Wps test -- dataResilienceParity.test.ts`
Expected: FAIL.

- [ ] **Step 3: Implement metadata extensions, `DataSanitizer`, and `DynamicRangeExpander` identically in C# and TS**

Use canonical FNV-1a 64-bit (or UTF-8 SHA-256 over normalized `\t`/`\n` serialization) so C# and TS produce byte-for-byte identical `sourceFingerprint` values with zero external crypto dependencies.

- [ ] **Step 4: Run full C# and TS tests to verify GREEN and commit**

Run: `dotnet test InkCraft.sln -c Release && npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS (0 failures, identical fingerprints across C# and TS).
Commit: `feat(data): add isomorphic DataSanitizer, DynamicRangeExpander and metadata fingerprint fields`

---

### Task 2: Collision-Free `CanvasLayoutEngine` & Transactional `AuxResizePlanner` (Isomorphic C# + TS)

**Files:**
- Create: `shared/rules/layout-presets.json`
- Create: `src/InkCraft.Core/Layout/CanvasLayoutEngine.cs`
- Create: `src/InkCraft.Core/Layout/AuxResizePlanner.cs`
- Create: `src/InkCraft.Wps/src/layout/canvasLayoutEngine.ts`
- Create: `src/InkCraft.Wps/src/layout/auxResizePlanner.ts`
- Create: `tests/InkCraft.Core.Tests/LayoutAndAuxResizeTests.cs`
- Create: `tests/InkCraft.Wps.Tests/layoutAndAuxResizeParity.test.ts`

**Interfaces:**
- Consumes: `shared/rules/layout-presets.json`, `ErrorCodes`.
- Produces:
  - `CanvasPlacement CanvasLayoutEngine.FindSlot(CanvasRect preferred, IReadOnlyList<CanvasRect> occupied, string presetId, double gapPt = 16)` (C#) & `findCanvasSlot(...)` (TS) — returns guaranteed non-overlapping `(LeftPt, TopPt, WidthPt, HeightPt)` snapped cleanly next to data or next free grid cell.
  - `AuxResizeDecision AuxResizePlanner.Plan(CellRect currentAux, int newTotalRows, int newCols, Func<CellRect, bool> isFree, bool allowDedicatedSheetFallback = true)` (C#) & `planAuxResize(...)` (TS) — returns `Action` (`InPlace | GrowInPlace | ShrinkAndClearTail | RelocateSameSheet | MigrateDedicatedSheet | Fail`), `TargetRect`, `TailClearRect?`, `OldClearRect?`.

- [ ] **Step 1: Write RED tests in `LayoutAndAuxResizeTests.cs` & `layoutAndAuxResizeParity.test.ts` (Review Focus #1 & #2)**

Assert:
- `CanvasLayoutEngine`: places new chart right of `UsedRange` with zero overlap against existing charts; wraps to row 2 when right column is occupied; honors all 4 presets in `layout-presets.json`.
- `AuxResizePlanner`:
  - Same size -> `InPlace`.
  - Grow (+5 rows) with free space below -> `GrowInPlace`.
  - Grow (+5 rows) with occupied cell/formula below -> `RelocateSameSheet` (new non-overlapping `TargetRect` + `OldClearRect` cleared ONLY AFTER rebind), or `MigrateDedicatedSheet` (`_InkCraft_Data`) when 20 same-sheet probes fail!
  - Shrink (10 rows -> 4 rows) -> `ShrinkAndClearTail` with exact `TailClearRect` covering rows 5..10 (never overlapping kept rows 1..4).

- [ ] **Step 2: Run MSTest and Vitest to verify RED**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --no-restore --filter "FullyQualifiedName~LayoutAndAuxResizeTests"` and `npm --prefix src/InkCraft.Wps test -- layoutAndAuxResizeParity.test.ts`
Expected: FAIL.

- [ ] **Step 3: Create `shared/rules/layout-presets.json` and implement `CanvasLayoutEngine` & `AuxResizePlanner` in C# and TS**

- [ ] **Step 4: Run full C# and TS tests to verify GREEN and commit**

Run: `dotnet test InkCraft.sln -c Release && npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS.
Commit: `feat(layout): add collision-free CanvasLayoutEngine and transactional AuxResizePlanner`

---

### Task 3: `ThemeRegistry`, Role-Aware Restyler v2 & Negative-`Q1` Boxplot Baseline (C# + TS)

**Files:**
- Create: `src/InkCraft.Core/Styling/ThemeRegistry.cs`
- Create: `src/InkCraft.Wps/src/styling/themeRegistry.ts`
- Modify: `src/InkCraft.Core/Charts/BoxplotCalculator.cs`
- Modify: `src/InkCraft.Wps/src/charts/boxplot.ts`
- Modify: `src/InkCraft.Excel/Styling/ExcelChartThemeStyler.cs`
- Modify: `src/InkCraft.Wps/src/styling/wpsChartThemeStyler.ts`
- Create: `tests/InkCraft.Core.Tests/ThemeAndRestyleTests.cs`
- Create: `tests/InkCraft.Wps.Tests/themeAndRestyle.test.ts`

**Interfaces:**
- Consumes: `shared/rules/themes.json`, `shared/rules/layout-presets.json`, `InkCraftMetadata.SeriesRoles`.
- Produces:
  - `ThemeDefinition ThemeRegistry.GetTheme(string themeId)` (C# & TS) loading all 3 themes (`ink_blue_orange`, `academic_okabe`, `business_slate`) + semantic colors directly from `themes.json`.
  - `BoxplotPlan.BaselineOffset` (0 when `min(Q1) >= 0`; `min(Q1, WhiskerLow) - 1` when `min(Q1) < 0` so `BaseSpacer = Q1 - BaselineOffset >= 0` everywhere — solving Review Focus #4!).
  - `ExcelChartThemeStyler.RestyleChart(dynamic chart, InkCraftMetadata meta, string themeId, string? canvasPreset = null)` and TS `restyleWpsChart(chart, meta, themeId, canvasPreset)` — strictly guards `transparentSpacer`, `thresholdBand`, `referenceLine`, `labelHelper` while applying chosen theme colors, 4-tier typography, and optional subtitle/footnote.

- [ ] **Step 1: Write RED tests in `ThemeAndRestyleTests.cs` & `themeAndRestyle.test.ts` (Review Focus #4 & #5)**

Assert:
- `ThemeRegistry` loads all 3 themes from `shared/rules/themes.json` with exact hex-to-BGR RGB conversion matching across C# and TS.
- `BoxplotCalculator` & `boxplot.ts`: for negative group `[-20, -10, -5, 0, 5]`, `BaselineOffset < 0`, `BaseSpacer >= 0`, `BaselineOffset + BaseSpacer == Q1`, `BaselineOffset + BaseSpacer + LowerBoxHeight == Median`, and `BaselineOffset + BaseSpacer + LowerBoxHeight + UpperBoxHeight == Q3` within `1e-9`! For all-positive datasets, `BaselineOffset == 0` (preserving existing fixture parity).
- `restyleWpsChart` on mock Boxplot / Gauge / Dumbbell / Bullet charts switches `primary`/`accent`/`outlier` colors to `academic_okabe` or `business_slate` while asserting `transparentSpacer.Format.Fill.Visible === 0`, `thresholdBand` untouched, and `labelHelper.MarkerStyle === -4142`!

- [ ] **Step 2: Run MSTest and Vitest to verify RED**

Run: `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj --no-restore --filter "FullyQualifiedName~ThemeAndRestyleTests"` and `npm --prefix src/InkCraft.Wps test -- themeAndRestyle.test.ts`
Expected: FAIL.

- [ ] **Step 3: Implement `ThemeRegistry`, negative-`Q1` `BaselineOffset` in Boxplot, and role-aware `RestyleChart` in C# and TS**

- [ ] **Step 4: Run full C# and TS tests to verify GREEN and commit**

Run: `dotnet test InkCraft.sln -c Release && npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS.
Commit: `feat(styling): add ThemeRegistry, role-aware restyler and negative-Q1 Boxplot baseline alignment`

---

### Task 4: Live Formula Upgrade (L1/L2), `ChartStatePreserver` & 6-Rule Native Chart Auditor (Excel + WPS)

**Files:**
- Create: `src/InkCraft.Excel/Engine/ExcelChartStatePreserver.cs`
- Create: `src/InkCraft.Excel/Engine/ExcelListObjectResolver.cs`
- Create: `src/InkCraft.Excel/Engine/ExcelChartAudit.cs`
- Create: `src/InkCraft.Wps/src/engine/wpsChartStatePreserver.ts`
- Create: `src/InkCraft.Wps/src/engine/wpsChartAudit.ts`
- Modify: `src/InkCraft.Excel/Poc2/{Poc2StatsBuilder,Poc3PrimitivesBuilder,Poc8DerivedBuilder}.cs`
- Modify: `src/InkCraft.Wps/src/poc2/{poc2StatsBuilder,poc3PrimitivesBuilder,poc8DerivedBuilder}.ts`
- Create: `tests/InkCraft.Wps.Tests/statePreserverAndAudit.test.ts`

**Interfaces:**
- Consumes: `ThemeRegistry`, `SheetNameEscaper`, `MetadataEnvelope`, `ExcelChartThemeStyler` / `wpsChartThemeStyler`.
- Produces:
  - `ChartVisualState Capture(dynamic chartObj)` & `Restore(dynamic chartObj, ChartVisualState state)` preserving `Left`, `Top`, `Width`, `Height`, user-modified `ChartTitle.Text`, and non-InkCraft `AlternativeText`.
  - `ListObjectBinding? ExcelListObjectResolver.TryResolve(dynamic sheet, dynamic sourceRange)` detecting Excel `ListObject` structured ranges for L1 auto-expanding linkage.
  - `ChartAuditReport AuditChart(dynamic chart)` + `ApplyOneClickPolish(dynamic chart, string themeId)` checking all 6 publication standards (typography `微软雅黑`, card border/plot area denoising, dashed `#E5E5E5` gridlines, theme palette contrast, legend hygiene, clean axes).
  - Live L2 formulas emitted in Dumbbell (`=MAX(0, D3-C3)` / `=MAX(0, C3-D3)`), Bullet (`=MAX(0, H3-G3)` / `=MAX(0, I3-H3)` referencing a clean KPI source block), and Mekko column callout labels + Waffle `CopyPicture` linked-picture option.

- [ ] **Step 1: Write RED Vitest tests in `statePreserverAndAudit.test.ts` (Review Focus #5)**

Assert:
- `ChartStatePreserver` saves custom `Left/Top/Width/Height` + user-edited title `"我的季度复盘"` + user AltText `"财务部图表"` and restores all of them after a simulated rebuild while updating the `<!--INKCRAFT:{...}-->` block in place.
- `auditWpsChart` flags non-`微软雅黑` fonts, missing dashed gridlines, and default box borders, and `applyWpsOneClickPolish` resolves all 6 findings cleanly without touching helper series.
- Dumbbell & Bullet builders emit real Excel 2016 `=MAX(0, ...)` formulas in batched 2D `Formula` writes.

- [ ] **Step 2: Run Vitest to verify RED**

Run: `npm --prefix src/InkCraft.Wps test -- statePreserverAndAudit.test.ts`
Expected: FAIL.

- [ ] **Step 3: Implement `ChartStatePreserver`, `ExcelListObjectResolver`, `ChartAudit`, and L2 formula upgrades across Excel & WPS**

- [ ] **Step 4: Build & run all tests to verify GREEN and commit**

Run: `dotnet build InkCraft.sln -c Release && dotnet test InkCraft.sln -c Release --no-build && npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test`
Expected: PASS.
Commit: `feat(linkage): add live L2 formulas, ChartStatePreserver, ListObject resolver and 6-rule chart auditor`

---

### Task 5: End-to-End Transactional Refresh & Dynamic Add/Delete Engine (Excel + WPS)

**Files:**
- Create: `src/InkCraft.Excel/Engine/ExcelTransactionalAuxManager.cs`
- Create: `src/InkCraft.Excel/Engine/ExcelChartRefreshEngine.cs`
- Create: `src/InkCraft.Wps/src/engine/wpsTransactionalAuxManager.ts`
- Create: `src/InkCraft.Wps/src/engine/wpsChartRefreshEngine.ts`
- Create: `tests/InkCraft.Wps.Tests/wpsRefreshEngine.test.ts`
- Create: `tests/InkCraft.Core.Tests/LiveExcelRefreshE2ETests.cs` (or headless COM harness invoked in verification)

**Interfaces:**
- Consumes: `DataSanitizer`, `DynamicRangeExpander`, `AuxResizePlanner`, `ChartStatePreserver`, `ThemeRegistry`, all Task 2/3 calculators.
- Produces:
  - `DirtyCheckResult CheckDirty(dynamic wb, dynamic chartObj)` — fast fingerprint & boundary diff (`IsDirty`, `ChangeSummary`, `ProposedRange`).
  - `RefreshOutcome RefreshChart(dynamic wb, dynamic chartObj, RefreshOptions? options = null)` — full transactional pipeline: Capture State → Expand/Shrink Range → Sanitize (abort non-destructively on `IC-E003`/`IC-E011`) → Recompute → Transactional Aux Grow/Shrink/Relocate → Rebind Series (including dynamic Boxplot outlier series add/remove!) → Reapply Theme → Restore State → Update `INKCRAFT` Metadata.
  - `CreateChartFromSelection(dynamic wb, dynamic selectionRange, CreateChartRequest req)` — real user-selection creation using `DataSanitizer`, `CanvasLayoutEngine`, `ThemeRegistry`, and `ExcelTransactionalAuxManager` / `wpsTransactionalAuxManager`!

- [ ] **Step 1: Write RED tests in `wpsRefreshEngine.test.ts` covering all 4 dynamic lifecycle scenarios (Review Focus #1, #2, #3, #5)**

Assert:
1. **Expand (+4 rows) with collision below**: relocates aux safely without touching occupied formula cell, rebinds series to expanded rows, clears old aux block, preserves user custom title & position, updates `sourceRows` & `sourceFingerprint`.
2. **Shrink (10 -> 4 rows, Boxplot outliers 2 -> 0)**: rebinds series BEFORE clearing rows 5..10, clears trailing aux cells, removes Series 5 (`outlier`) and trims `seriesRoles` to 4.
3. **Dirty/degenerate data (`n = 1` or `#N/A` all rows)**: returns `IC-E011`, performs ZERO mutations to existing aux cells or chart series (non-destructive abort!).
4. **Create from user selection**: runs `DataSanitizer`, places chart via `CanvasLayoutEngine` with zero overlap, writes `INKCRAFT` metadata with initial `sourceFingerprint`.

- [ ] **Step 2: Run Vitest to verify RED**

Run: `npm --prefix src/InkCraft.Wps test -- wpsRefreshEngine.test.ts`
Expected: FAIL.

- [ ] **Step 3: Implement `ExcelTransactionalAuxManager`, `ExcelChartRefreshEngine`, `wpsTransactionalAuxManager`, and `wpsChartRefreshEngine`**

- [ ] **Step 4: Run full Vitest + MSTest + Live Excel 2024 COM E2E Refresh Harness (value edit → +4 row expansion → -5 row shrinkage → dirty data abort) and commit**

Run: `dotnet build InkCraft.sln -c Release && dotnet test InkCraft.sln -c Release --no-build && npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test` + headless live Excel 2024 COM E2E refresh script verifying all 4 scenarios with 0 COM exceptions.
Expected: PASS.
Commit: `feat(engine): add transactional chart refresh, dynamic row expand/shrink, and selection-based chart creation`

---

### Task 6: Three-State Interactive TaskPane UX (WPF for Excel + WebView HTML/TS for WPS)

**Files:**
- Modify: `src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml`
- Modify: `src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml.cs`
- Modify: `src/InkCraft.Excel/TaskPane/PocTaskPaneHost.cs`
- Modify: `src/InkCraft.Wps/taskpane.html`
- Modify: `src/InkCraft.Wps/src/taskpane.ts`
- Create: `tests/InkCraft.Wps.Tests/wpsTaskPaneState.test.ts`

**Interfaces:**
- Consumes: `ExcelChartRefreshEngine`, `ExcelChartAudit`, `ThemeRegistry`, `CanvasLayoutEngine`, `HostCallGuard`, `shared/decision-tree/decision-tree.json`, and WPS equivalents (`wpsChartRefreshEngine`, `wpsChartAudit`, `readSelectionMetadata`).
- Produces:
  - Pure view-model state reducer (`resolveTaskPaneViewState`) tested in Vitest + bound cleanly in both WPF and WPS WebView:
    1. **Data Selection Mode**: shows range size, `DataSanitizer` health status, chart picker (Histogram, Boxplot, Dumbbell, Reversed Bar, Gauge, Bullet, Mekko, Rose, Waffle, Panel), Theme selector (3 themes), Canvas Preset selector (4 presets), Aux Mode toggle (`_InkCraft_Data` vs 同表安全右侧), and「基于当前选区生成图表」button.
    2. **InkCraft Chart Mode**: shows chart badge + linkage tier (`L1/L2/L3`), live **Dirty-Data Alert Banner** (`源数据已变更，点击一键无损刷新`) when `CheckDirty` reports changes, instant Theme switcher, Canvas Preset resizer, and「刷新图表」button.
    3. **Native Chart Mode**: shows 6-item audit checklist +「一键出版级精修」button.
  - Non-blocking passive polling (`TryExecuteNonBlocking` in Excel, `readSelectionMetadata` zero-`Value2` in WPS) + busy/reentrancy guard on every button click.

- [ ] **Step 1: Write RED Vitest tests in `wpsTaskPaneState.test.ts` asserting all 3 TaskPane modes, dirty-banner state transitions, and zero `Value2` IPC reads during passive sync**

- [ ] **Step 2: Run Vitest to verify RED**

Run: `npm --prefix src/InkCraft.Wps test -- wpsTaskPaneState.test.ts`
Expected: FAIL.

- [ ] **Step 3: Upgrade WPF `PocTaskPaneControl.xaml/.cs` + `PocTaskPaneHost.cs` and WPS `taskpane.html` + `src/taskpane.ts`**

- [ ] **Step 4: Build `.sln` (Release), run MSTest + TS `typecheck` + Vitest + `npm run build` and commit**

Run: `dotnet build InkCraft.sln -c Release && dotnet test InkCraft.sln -c Release --no-build && npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test && npm --prefix src/InkCraft.Wps run build`
Expected: PASS (0 warnings, 0 errors).
Commit: `feat(ux): upgrade Excel WPF and WPS TaskPane into three-state selection, dirty-refresh and audit panel`

---

### Task 7: Benchmark Workbook v3, Expanded OOXML Audit, `0.1.0-poc3` Installer & Verification Report

**Files:**
- Modify: `tests/InkCraft.Core.Tests/Phase0bReviewRegressionsTests.cs` (add OOXML checks for live Dumbbell/Bullet formulas, negative-`Q1` Boxplot, and 3-theme role preservation)
- Regenerate: `tests/fixtures/InkCraft_Benchmark.xlsx` (sanitized, zero `absPath`)
- Modify: `installer/InkCraft.iss` (bump `MyAppVersion` to `0.1.0-poc3`, preserving UTF-8 BOM)
- Modify: `src/InkCraft.Excel/Ribbon/InkCraftRibbon.cs` & `src/InkCraft.Wps/src/ribbonHandlers.ts` (bump About version string to `v0.1.0-poc3`)
- Create: `docs/superpowers/poc-reports/poc-batch3-hardening-report.md`

**Interfaces:**
- Consumes: All Task 1–6 deliverables.
- Produces:
  - `installer/Output/InkCraft-Setup-0.1.0-poc3.exe` compiled with Inno Setup 6.7.3.
  - `tests/fixtures/InkCraft_Benchmark.xlsx` verified by live Excel 2024 COM (including PNG visual exports inspected + automated OOXML assertions).
  - `docs/superpowers/poc-reports/poc-batch3-hardening-report.md` documenting all automated tests, live Excel E2E refresh/expand/shrink evidence, and dual-host acceptance checklist.

- [ ] **Step 1: Bump version strings to `0.1.0-poc3` (preserving UTF-8 BOM on `InkCraft.iss`), regenerate sanitized `InkCraft_Benchmark.xlsx` via live Excel 2024 COM (exercising live L2 formulas, negative-`Q1` Boxplot, 3-theme switch, and add/delete refresh), and export PNG previews for visual verification**

- [ ] **Step 2: Run full verification suite + Inno Setup compile**

Run: `dotnet build InkCraft.sln -c Release && dotnet test InkCraft.sln -c Release --no-build --verbosity minimal && npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps test && npm --prefix src/InkCraft.Wps run build && & 'C:\Program Files (x86)\Inno Setup 6\ISCC.exe' installer\InkCraft.iss`
Expected: Exit 0 across every command; `installer\Output\InkCraft-Setup-0.1.0-poc3.exe` created cleanly.

- [ ] **Step 3: Author `docs/superpowers/poc-reports/poc-batch3-hardening-report.md` and commit**

```bash
git add installer/InkCraft.iss src/ tests/ docs/superpowers/poc-reports/poc-batch3-hardening-report.md
git commit -m "chore(poc3): package 0.1.0-poc3 hardening release with live linkage, refresh resilience and 3-state TaskPane"
```
