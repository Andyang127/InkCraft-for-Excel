# M2 WinUI 3 Design System, Publication Chart Standard & Terminology Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Eliminate ad-hoc styling and scattered copy across Excel & WPS by establishing a single-source-of-truth **WinUI 3 Fluent 2 UI Design System**, **Fluent Modern Publication Chart & Dashboard Standard (Option B)**, **Intelligent Chart Wizard Workbench**, and **Professional Terminology Glossary** (with natural aliases, zero `"俗称"` and zero dev jargon).

**Architecture:** `shared/design/design-tokens.json` and `shared/copy/terminology-glossary.json` are embedded in `InkCraft.Core` and imported into `InkCraft.Wps`. All 4 Excel WPF views + new `AboutDialog` inherit a shared `src/InkCraft.Excel/UI/WinUI3Theme.xaml` resource dictionary; all 3 WPS WebView views inherit `src/InkCraft.Wps/src/ui/winui3.css`. All chart binders and `ThemeRegistry` read calibrated WinUI 3 Fluent / Editorial / Okabe-Ito tokens with backwards-compatible theme ID mapping (`ink_blue_orange` -> `fluent_modern`). Automated C# and Vitest guards enforce terminology cleanliness and token parity across every XML, XAML, HTML, and JSON surface.

**Tech Stack:** C# / .NET Framework 4.8 (WPF `ResourceDictionary`, Excel-DNA 1.8.0, MSTest), TypeScript / ES2020 (WPS JSAPI, CSS custom properties, esbuild, Vitest), Inno Setup 6.7.3 Unicode.

**Spec:** [docs/superpowers/specs/2026-12-25-m2-design-system-winui3-and-terminology-design.md](../specs/2026-12-25-m2-design-system-winui3-and-terminology-design.md)

## Global Constraints

- **Zero External UI NuGet Dependencies:** Keep pure `.NET 4.8` WPF styles (zero external UI assemblies in `.xll`), zero outbound network requests, zero UAC, zero force-killing of host processes.
- **Strict Terminology Blacklist (Automated Test Gate):** Zero occurrences of `"俗称"`, `"探活"`, `"测试编辑态"`, `"交付关于"` (must be `"交付与关于"`), or `"PoC"` in any user-facing UI (Ribbon XML, XAML, HTML, TS/C# dialogs, DecisionTreeEngine).
- **Backwards Compatibility:** `ThemeRegistry.GetTheme("ink_blue_orange")` and `getTheme("ink_blue_orange")` MUST resolve cleanly to the default `fluent_modern` theme so existing `settings.json` files and chart metadata remain 100% valid.
- **Dual-Host Parity & Icon Coverage:** Every WPS Ribbon control uses `getImage="GetImage"` -> `images/*.png` (31 icons); Excel uses embedded `getImage="GetButtonImage"`; WinUI 3 tokens match across `WinUI3Theme.xaml` and `winui3.css`.

## Review Focus

1. **Zero Blacklisted Copy Leakage:** No user-facing string in `Ribbon.xml`, `ribbon.xml`, `ribbon-config.json`, `*.xaml`, `*.html`, `DecisionTreeEngine`, or `InkCraftRibbon`/`ribbonHandlers` may contain `"俗称"`, `"探活"`, `"测试编辑态"`, `"交付关于"`, or `"PoC"`. (Pinned in Task 1 & Task 4)
2. **Legacy Theme ID Migration Safety:** Existing workbooks or `settings.json` storing `ink_blue_orange` or `business_slate` must transparently resolve to calibrated `fluent_modern` / `editorial_slate` without throwing or falling back to wrong colors. (Pinned in Task 1)
3. **Wizard Live Selection Matcher & Sample Insertion Edge Cases:** Wizard must gracefully handle empty selection, 1-column selection, text-only selection, or missing ActiveSheet without crashing, and "插入示例数据" must land on a clean non-destructive range/sheet without overwriting user data. (Pinned in Task 3)
4. **Bullet Adaptive ErrorBar Cap & Semantic Palette Parity:** Bullet target ErrorBar fixed width must scale as `Math.Max(1e-6, axisMax * 0.0001)` (never oversized on `[0, 0.1]` ratio KPIs), and Slope/Gauge/Bullet/Waffle colors must come strictly from `DesignTokens` (zero inline hex/BGR drift between C# and TS). (Pinned in Task 5)
5. **WinUI 3 Visual Consistency & DPI Crispness:** All 5 Excel WPF windows/controls (`WinUI3Theme.xaml`) and 3 WPS HTML pages (`winui3.css`) must compile cleanly on .NET 4.8 WPF (no unsupported WPF Core-only properties!) and render cleanly without clipped text at 100%/125%/150% DPI. (Pinned in Task 2 & Task 3)

---

### Task 1: Single Source of Truth — `design-tokens.json`, `terminology-glossary.json` & Calibrated `themes.json`

**Files:**
- Create: `shared/design/design-tokens.json`
- Create: `shared/copy/terminology-glossary.json`
- Modify: `shared/rules/themes.json` (upgrade to `fluent_modern` default Option B, `editorial_slate`, `academic_okabe` + semantic tokens)
- Modify: `src/InkCraft.Core/InkCraft.Core.csproj` (embed `design-tokens.json` & `terminology-glossary.json`)
- Create: `src/InkCraft.Core/Design/DesignTokens.cs`
- Create: `src/InkCraft.Core/Copy/TerminologyRegistry.cs`
- Create: `src/InkCraft.Wps/src/design/designTokens.ts`
- Create: `src/InkCraft.Wps/src/copy/terminologyRegistry.ts`
- Modify: `src/InkCraft.Core/Styling/ThemeRegistry.cs` & `src/InkCraft.Wps/src/styling/themeRegistry.ts` (alias `ink_blue_orange` -> `fluent_modern`, `business_slate` -> `editorial_slate`, expose semantic chart colors)
- Test: `tests/InkCraft.Core.Tests/DesignSystemAndTerminologyTests.cs`
- Test: `tests/InkCraft.Wps.Tests/designSystemAndTerminology.test.ts`

**Interfaces:**
- Produces:
  - `DesignTokens.Current` / `designTokens` (UI colors/radii/typography + Chart publication specs + semantic BGR/hex tokens for Slope, Bullet, Gauge, Waffle, Dashboard tables).
  - `TerminologyRegistry.GetChartTerm(key)` / `getChartTerm(key)` returning `{ key, canonicalName, ribbonLabel, aliases[], summary, requiredColumns, sampleTable[][] }`, plus `TerminologyRegistry.GetGroupLabel(id)` & `GetControlCopy(id)` with zero `"俗称"` or dev jargon.

- [ ] **Step 1: Write failing tests in `DesignSystemAndTerminologyTests.cs` & `designSystemAndTerminology.test.ts`** (assert `fluent_modern` is default `#0067C0`, legacy `ink_blue_orange`/`business_slate` map cleanly, all 17 charts + 5 groups exist in `terminology-glossary.json` with sample tables, and zero blacklisted words exist).
- [ ] **Step 2: Run MSTest & Vitest to confirm RED.**
- [ ] **Step 3: Create `design-tokens.json`, `terminology-glossary.json`, update `themes.json`, and implement isomorphic `DesignTokens`, `TerminologyRegistry`, and `ThemeRegistry` upgrades.**
- [ ] **Step 4: Run full C# + WPS suites to confirm GREEN and commit.**

---

### Task 2: WinUI 3 Fluent 2 Control Theme System (`WinUI3Theme.xaml` + `winui3.css`) & Core Dialog/Pane Overhaul

**Files:**
- Create: `src/InkCraft.Excel/UI/WinUI3Theme.xaml` (pure .NET 4.8 WPF Fluent 2 ResourceDictionary: `#F3F3F3` Mica canvas, `#FFFFFF` cards + `#E5E5E5` hairline borders + `CornerRadius="8"`, Fluent Accent `#0067C0` primary/secondary/subtle buttons, Fluent `ComboBox`/`TextBox`/`ListBoxItem` with 3px left Accent Pill, clean modern `ScrollBar`, `InfoBar`, `Badge`)
- Create: `src/InkCraft.Excel/Dialogs/AboutDialog.xaml` & `AboutDialog.xaml.cs` (WinUI 3 About & Redacted Diagnostics window replacing legacy `MessageBox`)
- Create: `src/InkCraft.Wps/src/ui/winui3.css` (exact CSS custom-property twin of `WinUI3Theme.xaml`)
- Modify: `src/InkCraft.Excel/Dialogs/SettingsDialog.xaml`, `TrendErrorDialog.xaml`, `TaskPane/PocTaskPaneControl.xaml` (apply `WinUI3Theme.xaml`, remove dev `"手动探活（测试编辑态 IC-E012）"` button/copy, upgrade copy to professional terminology)
- Modify: `src/InkCraft.Wps/taskpane.html`, `trend-error.html`, `scripts/build.mjs` (copy `winui3.css` into `dist/`, apply unified WinUI 3 layout & professional terminology)
- Test: `tests/InkCraft.Wps.Tests/uiWinUI3AndCopyGuard.test.ts` (asserts all XAML & HTML files link WinUI 3 theme, zero blacklisted copy across all XAML/HTML files, and `dist/winui3.css` is built)

**Interfaces:**
- Consumes: `shared/design/design-tokens.json`, `shared/copy/terminology-glossary.json`.
- Produces: Reusable `WinUI3Theme.xaml` & `winui3.css` consumed by all dialogs/panes including Task 3's Chart Wizard Workbench.

- [ ] **Step 1: Write failing guard test `uiWinUI3AndCopyGuard.test.ts` -> confirm RED.**
- [ ] **Step 2: Author `WinUI3Theme.xaml`, `AboutDialog.xaml/.cs`, `winui3.css`, and upgrade Settings, TrendError, and TaskPane across Excel & WPS.**
- [ ] **Step 3: Run `dotnet build InkCraft.sln`, MSTest, `tsc --noEmit`, Vitest, and `wps build` -> confirm GREEN and commit.**

---

### Task 3: Intelligent WinUI 3「图表选型向导」Workbench (Search + Selection Matcher + Mini Sample Preview + Insert Sample Data)

**Files:**
- Modify: `src/InkCraft.Core/Wizard/DecisionTreeEngine.cs` & `src/InkCraft.Wps/src/wizard/decisionTreeEngine.ts` (consume `TerminologyRegistry`, add `SearchCharts(query)`, `EvaluateSelectionMatch(chartKey, selectionProfile)`, and `SampleTable` per chart)
- Rewrite: `src/InkCraft.Excel/Dialogs/ChartWizardDialog.xaml` & `ChartWizardDialog.xaml.cs` (WinUI 3 880×580 workbench: top search box, live Selection InfoBar, left goal nav with Accent Pill, center icon+badge chart cards, right detail card with natural aliases, statistical guidance, mini sample data preview table,「基于当前选区生成」+「插入标准示例数据」dual CTA)
- Rewrite: `src/InkCraft.Wps/wizard.html` & `src/InkCraft.Wps/src/wizard.ts` (isomorphic WinUI 3 HTML workbench with search, selection matcher, 32px `images/*.png` preview, mini sample table, and one-click sample insertion / direct chart creation)
- Test: `tests/InkCraft.Core.Tests/M2CalculatorsAndWizardTests.cs` & `tests/InkCraft.Wps.Tests/m2CalculatorsAndWizard.test.ts` (extend with search by alias e.g. `"二八"`/`"蝴蝶"`, selection column-match scoring, and sample table presence for all 17 charts)

**Interfaces:**
- Consumes: `TerminologyRegistry`, `WinUI3Theme.xaml`, `winui3.css`, `shared/assets/icons/*.png`.
- Produces: `SelectionProfile`, `DecisionTreeEngine.Search`, `DecisionTreeEngine.EvaluateMatch`, enhanced `ChartWizardDialog` (`SelectedAction`: `"create"` | `"insertSample"`).

- [ ] **Step 1: Add failing tests for Wizard search (by canonical name & natural alias), selection compatibility matching, and 17-chart sample tables -> confirm RED.**
- [ ] **Step 2: Upgrade `DecisionTreeEngine` (C# & TS) and rebuild `ChartWizardDialog` (WPF) + `wizard.html`/`wizard.ts` (WPS).**
- [ ] **Step 3: Run full C# + WPS build/test suites -> confirm GREEN and commit.**

---

### Task 4: Ribbon XML, Terminology Sweep & 31-Icon Fluent Palette Refresh

**Files:**
- Modify: `shared/rules/ribbon-config.json` (`交付与关于`, `纵轴归零`, `样式提纯`, `量级缩写`, `撤销样式`, `墨语工作台`)
- Modify: `src/InkCraft.Excel/Ribbon/Ribbon.xml` & `InkCraftRibbon.cs` (apply uniform four-part professional `screentip`/`supertip`, wire WinUI 3 `AboutDialog`, wire Wizard `"insertSample"` + `"create"` actions, pass live `SelectionProfile` into `ChartWizardDialog`)
- Modify: `src/InkCraft.Wps/ribbon.xml` & `src/InkCraft.Wps/src/ribbonHandlers.ts` (aligned group/button labels and professional copy, all 31 controls `getImage="GetImage"`)
- Modify: `tools/generate-brand-icons.ps1` (calibrate icon generator palette to WinUI 3 Fluent tokens `#0067C0` / `#CA5010` / `#0F7B0F` / `#C42B1C` / `#1A1D21` and regenerate all 31 PNGs + `inkcraft.ico`)
- Test: `tests/InkCraft.Wps.Tests/m1RibbonAndIcons.test.ts` (verify updated professional labels, zero blacklisted strings in Ribbon XML/config, and 31/31 PNG icons)

- [ ] **Step 1: Extend `m1RibbonAndIcons.test.ts` to assert professional Ribbon labels (`交付与关于`, `样式提纯`, `量级缩写`, `撤销样式`, `纵轴归零`) and zero blacklisted words -> confirm RED.**
- [ ] **Step 2: Update `ribbon-config.json`, Excel & WPS Ribbon XML/handlers, and regenerate Fluent-calibrated 31 PNGs + `.ico`.**
- [ ] **Step 3: Run full C# + WPS build/test/bundle suites -> confirm GREEN and commit.**

---

### Task 5: Publication Chart Styling Engine & Benchmark Dashboard Standard + Visual Inspection + `InkCraft-Setup-0.1.0-m2.exe`

**Files:**
- Modify: `src/InkCraft.Excel/Styling/ExcelChartThemeStyler.cs` & `src/InkCraft.Wps/src/styling/wpsChartThemeStyler.ts` (drive typography, subtle `#E5E7EB` card frame, `#EAECEF` 0.5pt dashed gridlines, `#1A1D21`/`#5C6672`/`#424A53` ink hierarchy from `DesignTokens`)
- Modify: `src/InkCraft.Excel/Engine/ExcelM2ChartBinder.cs`, `ExcelM1ChartBinder.cs`, `src/InkCraft.Wps/src/engine/wpsM2ChartBinder.ts`, `wpsM1ChartBinder.ts` (eliminate all hardcoded old Matplotlib BGRs; pull Slope/Bullet/Gauge/Waffle semantic tokens from `DesignTokens`; adaptive Bullet ErrorBar width `Math.Max(1e-6, axisMax * 0.0001)`)
- Modify: `tests/fixtures/InkCraft_Benchmark.xlsx` (rebuild `M2_全图库与原生增强` live on Excel 2024 using standardized banner header, styled publication data tables, and strict 2-column `460×280pt` aligned chart grid with `18pt` gutters; strip `<x15ac:absPath .../>`)
- Modify: `docs/superpowers/poc-reports/m2-library-and-native-report.md` (append Design System, WinUI 3 UI, Terminology & Visual Audit summary)
- Test: `tests/InkCraft.Core.Tests/DesignSystemAndTerminologyTests.cs` & `tests/InkCraft.Wps.Tests/m2ChartEngine.test.ts` (verify Fluent semantic colors, adaptive Bullet ErrorBar width on `[0, 0.1]` ratio KPI)

- [ ] **Step 1: Add failing tests for Fluent semantic chart colors & adaptive Bullet ErrorBar cap -> confirm RED.**
- [ ] **Step 2: Refactor C# & TS stylers and M1/M2 chart binders to consume `DesignTokens` exclusively.**
- [ ] **Step 3: Run live Excel 2024 COM script to build the publication-formatted `M2_全图库与原生增强` dashboard, export 300 DPI PNGs of Slope, Bullet, Gauge, Panel, and Native Combo, and visually inspect every PNG via `read_file`.**
- [ ] **Step 4: Recompile `installer/Output/InkCraft-Setup-0.1.0-m2.exe`, run full MSTest + Vitest, commit, and run fresh independent `pro` whole-branch review.**
