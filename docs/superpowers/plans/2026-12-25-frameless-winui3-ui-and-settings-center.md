# Frameless WinUI 3 UI Architecture, Unified Dialog Service & Full Settings Center Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Deliver a complete, cohesive, frameless WinUI 3 Fluent 2 UI system across 100% of Excel WPF and WPS WebView surfaces — eliminating every legacy `MessageBox.Show` and `alert/confirm/prompt`, introducing full custom native control templates (`ComboBox`, `ToggleSwitch`, `SearchBox`, `SettingsCard`, `ScrollBar`, `ContentDialog`, `Toast`), a rich 5-category WinUI 3 Settings Center on both hosts, and a visually upgraded frameless Chart Wizard with vector chart previews.

**Architecture:** Build a zero-dependency .NET 4.8 WPF WinUI 3 foundation (`Win11WindowChrome` using `WindowChrome` + Win11 DWM rounded corners without `AllowsTransparency`, full `WinUI3Theme.xaml` control templates, `WinUiContentDialog`, `WinUiToastWindow`, `ChartSchematicPreview`) mirrored 1:1 in WPS WebView (`winui3.css`, `settings.html`, `about.html`, `choice-dialog.html`, `export-dialog.html`, upgraded `wizard.html`/`taskpane.html`/`trend-error.html`). Extend `InkCraftSettings` / `WpsInkCraftSettings` backwards-compatibly and wire every new preference into real styling, aux-sheet visibility, export naming, rollback depth, and feedback mode. Enforce zero legacy popups and zero forbidden copy via automated C# and Vitest gates, plus headless WPF `RenderTargetBitmap` screenshot verification.

**Tech Stack:** C# / .NET Framework 4.8 (WPF `WindowChrome`, Win32 `dwmapi.dll` DWM attributes, Excel-DNA 1.8.0, MSTest), TypeScript / ES2020 (WPS JSAPI, CSS custom properties, inline SVG schematics, esbuild, Vitest), Inno Setup 6.7.3 Unicode.

**Spec:** [docs/superpowers/specs/2026-12-25-frameless-winui3-ui-and-settings-center-design.md](../specs/2026-12-25-frameless-winui3-ui-and-settings-center-design.md)

## Global Constraints

- **Zero External UI NuGet Dependencies:** Pure .NET Framework 4.8 WPF + P/Invoke `dwmapi.dll` only; keep single-file packed `.xll` self-contained and verified under `Assembly.Load(byte[])`.
- **Zero Legacy Popups (Automated Test Gate):** 0 occurrences of `MessageBox.Show` in `src/InkCraft.Excel/**/*.cs` and 0 occurrences of `alert(`, `confirm(`, `prompt(` in `src/InkCraft.Wps/src/**/*.ts`.
- **Zero Blacklisted Copy:** Maintain 0 occurrences of `"俗称"`, `"探活"`, `"测试编辑态"`, `"交付关于"`, `"PoC"` across all UI/Ribbon/glossary surfaces.
- **No `AllowsTransparency="True"` on Frameless Windows:** Use `WindowStyle="None"` + `WindowChrome` + Win11 DWM `DWMWA_WINDOW_CORNER_PREFERENCE` so hardware acceleration, native drop shadow, Excel owner centering, and high-DPI crispness stay intact on Win10 & Win11.
- **Full Settings Compatibility:** Existing `settings.json` files (missing new fields or storing `ink_blue_orange`/`business_slate`) MUST deserialize cleanly with safe defaults and zero data loss.

## Review Focus

1. **Excel-DNA In-Memory Byte-Array Load Safety (`Assembly.Load(byte[])`):** All new frameless WPF windows (`SettingsDialog`, `ChartWizardDialog`, `WinUiContentDialog`, `WinUiToastWindow`, `TrendErrorDialog`, `AboutDialog`) and `WinUI3Theme.xaml` control templates MUST instantiate cleanly when `InkCraft.Excel.dll` has an empty `Assembly.Location` (no relative file paths or invalid Pack URIs). (Pinned in Task 1 & Task 6)
2. **DWM Fallback on Windows 10 / Older Builds:** Calling `DwmSetWindowAttribute` for attributes `33`/`34` must silently ignore non-zero HRESULTs or `DllNotFoundException`/`EntryPointNotFoundException` so Win10 hosts still render cleanly with `WindowChrome` 1px frame. (Pinned in Task 1)
3. **Settings Migration & Every Setting Actually Wired:** Loading a minimal Phase-1 `settings.json` (`{ "DefaultThemeId": "ink_blue_orange" }`) must fill all new properties (`DefaultFontFamily`, `AutoApplyPolishOnCreate`, `ShowDataLabelsByDefault`, `HideDedicatedAuxSheet`, `StyleRollbackCapacity`, `DefaultExportFormat`, `ExportFileNameTemplate`, `SuccessFeedbackMode`, `AutoOpenTaskPaneOnCreate`) with valid defaults, and corrupt/out-of-range values (e.g., `StyleRollbackCapacity = -5` or invalid filename template chars) must sanitize cleanly. (Pinned in Task 3)
4. **Non-Blocking Toast Lifecycle & Owner Safety:** `WinUiToastWindow` must never steal keyboard focus from Excel (`ShowActivated="False"`), must safely close on timer even if Excel closes, and must fall back cleanly to `WinUiContentDialog` when `SuccessFeedbackMode == "dialog"` or when `Warnings.Count > 0` / errors occur. (Pinned in Task 2)
5. **WPS Modal Dialog Return Channel & Cancellation Safety:** Clicking Close / Cancel on WPS `choice-dialog.html`, `export-dialog.html`, or `settings.html` must NEVER mutate the active chart, workbook, or saved settings, and must gracefully degrade if `window.wps.ShowDialog` is unavailable in unit-test or older WPS environments. (Pinned in Task 2 & Task 3)

---

### Task 1: Frameless WinUI 3 Foundation — `Win11WindowChrome` & Full Control Templates (`WinUI3Theme.xaml` + `winui3.css`)

**Files:**
- Create: `src/InkCraft.Excel/UI/Win11WindowChrome.cs` (DWM Win11 rounded corners + border tint + `WindowChrome` helper + Excel parent owner attachment + Esc close + drag titlebar)
- Create: `src/InkCraft.Excel/UI/WinUiTitleBar.xaml` & `WinUiTitleBar.xaml.cs` (Reusable frameless WinUI 3 integrated titlebar with brand mark, title, optional subtitle badge, and Fluent red-hover `✕` close button)
- Rewrite: `src/InkCraft.Excel/UI/WinUI3Theme.xaml` (Complete pure .NET 4.8 templates: `ComboBox` + `ComboBoxItem` popup, `WinUiToggleSwitch`, `CheckBox`, `RadioButton`, thin modern `ScrollBar`, `WinUiSearchBox` with placeholder + icon + clear button, `WinUiSettingsCard`, `WinUiSegmentedRadio`, `WinUiDangerButton`, `WinUiInfoBar`)
- Upgrade: `src/InkCraft.Wps/src/ui/winui3.css` (Full CSS twin: `.winui-titlebar`, `.winui-switch`, `.winui-settings-card`, `.winui-search-wrap`, `.winui-segmented`, `.winui-toast`, `.winui-choice-card`, custom `<select>`, modern thin scrollbars)
- Test: `tests/InkCraft.Wps.Tests/uiWinUI3AndCopyGuard.test.ts` (assert full control templates exist in `WinUI3Theme.xaml` & `winui3.css`, and `Win11WindowChrome.cs` avoids `AllowsTransparency`)

**Interfaces:**
- Produces:
  - `Win11WindowChrome.Apply(Window window, bool resizable = false, IntPtr ownerHwnd = default)`
  - `WinUiTitleBar` UserControl (`TitleText`, `SubtitleText`, `CloseRequested` event)
  - WPF Styles: `WinUiToggleSwitch`, `WinUiSearchBox`, `WinUiSettingsCard`, `WinUiSegmentedRadio`, `WinUiDangerButton`, `WinUiChoiceCardButton`, plus implicit full templates for `ComboBox`, `CheckBox`, `RadioButton`, `ScrollBar`.

- [ ] **Step 1: Extend `uiWinUI3AndCopyGuard.test.ts` with failing assertions for full WinUI 3 control templates (`WinUiToggleSwitch`, `WinUiSettingsCard`, `WinUiSearchBox`, `ComboBox` ControlTemplate, `ScrollBar` ControlTemplate, `Win11WindowChrome.cs`) -> run Vitest to confirm RED.**
- [ ] **Step 2: Implement `Win11WindowChrome.cs`, `WinUiTitleBar.xaml/.cs`, full `WinUI3Theme.xaml`, and upgraded `winui3.css`.**
- [ ] **Step 3: Build `InkCraft.sln` (0 warnings/errors), verify `Assembly.Load(byte[])` resource loading, run Vitest -> confirm GREEN and commit.**

---

### Task 2: Unified WinUI 3 Dialog & Toast Service — Zero `MessageBox.Show` & Zero `alert/confirm/prompt`

**Files:**
- Create: `src/InkCraft.Excel/UI/WinUiContentDialog.xaml` & `WinUiContentDialog.xaml.cs` (Frameless WinUI 3 modal dialog supporting Message, Confirm, Destructive Confirm, and Visual Choice Cards)
- Create: `src/InkCraft.Excel/UI/WinUiToastWindow.xaml` & `WinUiToastWindow.xaml.cs` (Frameless non-activating auto-dismiss Fluent toast banner for routine success feedback)
- Create: `src/InkCraft.Excel/UI/WinUiDialogService.cs` (Centralized Excel dialog & toast facade respecting `SuccessFeedbackMode` setting)
- Create: `src/InkCraft.Wps/choice-dialog.html` & `src/InkCraft.Wps/src/choiceDialog.ts` (Reusable frameless WinUI 3 option-card / confirm / message dialog via `localStorage` request/response handshake for WPS `ShowDialog`)
- Create: `src/InkCraft.Wps/export-dialog.html` & `src/InkCraft.Wps/src/exportDialog.ts` (Frameless WinUI 3 WPS export path & DPI disclaimer dialog)
- Modify: `src/InkCraft.Wps/src/ui/wpsDialogBridge.ts` (Create — clean WPS `ShowDialog` modal/toast helper used by `ribbonHandlers.ts`)
- Modify: `src/InkCraft.Wps/scripts/build.mjs` (Bundle & copy `choice-dialog.html`/`choiceDialog.js`, `export-dialog.html`/`exportDialog.js`)
- Test: `tests/InkCraft.Wps.Tests/uiWinUI3AndCopyGuard.test.ts` (Add hard guard: 0 `MessageBox.Show` in `src/InkCraft.Excel/**/*.cs`, 0 `alert(`/ `confirm(`/ `prompt(` in `src/InkCraft.Wps/src/**/*.ts`)

**Interfaces:**
- Consumes: `Win11WindowChrome`, `WinUiTitleBar`, `WinUI3Theme.xaml`, `winui3.css`.
- Produces:
  - `WinUiDialogService.ShowInfo/ShowSuccess/ShowWarning/ShowError/ShowConfirm/ShowChoiceCards/ShowFeedback`
  - `wpsDialogBridge` (`openWpsChoiceDialog`, `openWpsMessageDialog`, `openWpsExportDialog`).

- [ ] **Step 1: Add failing zero-legacy-popup guard test in `uiWinUI3AndCopyGuard.test.ts` -> run Vitest to confirm RED (catches current 16 `MessageBox.Show` + 30 `alert/confirm/prompt`).**
- [ ] **Step 2: Build `WinUiContentDialog`, `WinUiToastWindow`, `WinUiDialogService`, and WPS `choice-dialog` / `export-dialog` / `wpsDialogBridge`.**
- [ ] **Step 3: Note: Ribbon wiring finishes full zero-popup switch in Task 5; run build + unit tests for new dialog components and commit Task 2.**

---

### Task 3: Extended Settings Schema & Full 5-Category Frameless WinUI 3 Settings Center (Excel + WPS)

**Files:**
- Modify: `src/InkCraft.Core/Config/InkCraftSettings.cs` & `src/InkCraft.Core/Config/SettingsStore.cs` (Add `DefaultFontFamily`, `AutoApplyPolishOnCreate`, `ShowDataLabelsByDefault`, `HideDedicatedAuxSheet`, `StyleRollbackCapacity`, `DefaultExportFormat`, `ExportFileNameTemplate`, `SuccessFeedbackMode`, `AutoOpenTaskPaneOnCreate`, plus `FormatExportFileName(chartType, ext)` helper & strict normalization/sanitization)
- Modify: `src/InkCraft.Wps/src/config/wpsSettingsStore.ts` (Exact isomorphic fields, normalization, and filename template helper)
- Rewrite: `src/InkCraft.Excel/Dialogs/SettingsDialog.xaml` & `SettingsDialog.xaml.cs` (Frameless `780×540` WinUI 3 `NavigationView` + `SettingsCard` 5-category Settings Center with live 6-color theme swatch preview strip, `ToggleSwitch` controls, live export filename preview, open log folder button, redacted diagnostics copy, and WinUI 3 reset confirmation)
- Create: `src/InkCraft.Wps/settings.html` & `src/InkCraft.Wps/src/settings.ts` (Exact 5-category WinUI 3 Settings Center for WPS!)
- Create: `src/InkCraft.Wps/about.html` & `src/InkCraft.Wps/src/about.ts` (Dedicated WinUI 3 About & Diagnostics dialog for WPS!)
- Modify: `src/InkCraft.Wps/scripts/build.mjs` (Bundle & copy `settings.html`/`settings.js`, `about.html`/`about.js`)
- Test: `tests/InkCraft.Core.Tests/M1SettingsAndLoggerTests.cs` & `tests/InkCraft.Wps.Tests/m1SettingsStore.test.ts` (Extend with legacy partial-JSON migration, new fields round-trip, out-of-range sanitization, and `FormatExportFileName` tests)

**Interfaces:**
- Consumes: `Win11WindowChrome`, `WinUiTitleBar`, `WinUI3Theme.xaml`, `WinUiDialogService`, `ThemeRegistry`.
- Produces: Complete `InkCraftSettings` / `WpsInkCraftSettings`, frameless `SettingsDialog` (Excel) & `settings.html` / `about.html` (WPS).

- [ ] **Step 1: Add failing MSTest & Vitest tests for new settings fields, legacy partial-JSON migration, invalid value clamping, and filename templating -> confirm RED.**
- [ ] **Step 2: Upgrade `InkCraftSettings`, `SettingsStore`, `wpsSettingsStore`, rebuild Excel `SettingsDialog`, and create WPS `settings.html`/`settings.ts` & `about.html`/`about.ts`.**
- [ ] **Step 3: Run `dotnet build` + MSTest + `tsc` + Vitest + `wps build` -> confirm GREEN and commit.**

---

### Task 4: Upgraded Frameless WinUI 3「智能图表选型向导」with Vector Chart Previews & Smart Filter (Excel + WPS)

**Files:**
- Create: `src/InkCraft.Excel/UI/ChartSchematicPreview.cs` (Pure WPF `Canvas` generator rendering crisp `160×92` WinUI 3 Fluent Light vector mini-diagrams for all 17 InkCraft charts + native fallback — Pareto, Histogram, Boxplot, SPC, Gantt, Dumbbell, Tornado, Quadrant, Lollipop, Slope, Step, Bullet, Gauge, Mekko, Waffle, Rose, Panel!)
- Create: `src/InkCraft.Wps/src/ui/chartSchematicSvg.ts` (Exact inline SVG `160×92` mini-diagram twin for WPS Wizard!)
- Rewrite: `src/InkCraft.Excel/Dialogs/ChartWizardDialog.xaml` & `ChartWizardDialog.xaml.cs` (Frameless `960×640` WinUI 3 workbench: integrated titlebar, `WinUiSearchBox` with placeholder + icon + clear button, segmented filter `全部图表` / `兼容当前选区`, visual `ChartSchematicPreview` banner in detail pane, mini sample table, and 3 smooth actions:「仅插入示例」「插入示例并生成」「基于当前选区生成」)
- Rewrite: `src/InkCraft.Wps/wizard.html` & `src/InkCraft.Wps/src/wizard.ts` (Exact frameless-style WinUI 3 twin with inline SVG schematics, `仅看兼容选区` toggle, and instant sample insert + auto-create option)
- Test: `tests/InkCraft.Core.Tests/M2CalculatorsAndWizardTests.cs` & `tests/InkCraft.Wps.Tests/m2CalculatorsAndWizard.test.ts` (Verify all 17 chart keys produce non-empty vector schematic SVG/coverage & filter compatibility)

**Interfaces:**
- Consumes: `Win11WindowChrome`, `WinUiTitleBar`, `WinUI3Theme.xaml`, `DecisionTreeEngine`, `TerminologyRegistry`, `DesignTokens`.
- Produces: `ChartWizardDialog.SelectedAction` (`"create"` | `"insertSample"` | `"insertSampleAndCreate"`), `ChartSchematicPreview.Build(chartKey)`, `renderChartSchematicSvg(chartKey)`.

- [ ] **Step 1: Add failing tests asserting all 17 chart keys have schematic visual previews and compatible-only filtering works -> confirm RED.**
- [ ] **Step 2: Build `ChartSchematicPreview.cs`, `chartSchematicSvg.ts`, and upgrade `ChartWizardDialog` (Excel) & `wizard.html`/`wizard.ts` (WPS).**
- [ ] **Step 3: Run full build + MSTest + Vitest + `wps build` -> confirm GREEN and commit.**

---

### Task 5: Frameless Conversion of Remaining Views, Complete Ribbon & Settings Wiring, and Zero-Popup Lock-In

**Files:**
- Modify: `src/InkCraft.Excel/Dialogs/TrendErrorDialog.xaml` & `.cs` (Convert to frameless `Win11WindowChrome` + `WinUiTitleBar` + `WinUiSegmentedRadio` + `WinUiToggleSwitch`)
- Modify: `src/InkCraft.Excel/Dialogs/AboutDialog.xaml` & `.cs` (Convert to frameless `Win11WindowChrome` + `WinUiTitleBar` + crisp brand mark + inline copy toast)
- Modify: `src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml` & `.cs` (Use custom `ComboBox` & WinUI 3 cards/feedback cleanly)
- Modify: `src/InkCraft.Wps/trend-error.html`, `src/InkCraft.Wps/taskpane.html` (Align segmented controls, switches, frameless header)
- Modify: `src/InkCraft.Excel/Ribbon/InkCraftRibbon.cs` (Replace EVERY remaining `MessageBox.Show` with `WinUiDialogService` `ShowChoiceCards`/`ShowConfirm`/`ShowFeedback`; wire `insertSampleAndCreate`, `ExportFileNameTemplate`, `DefaultExportFormat`, `SuccessFeedbackMode`, `AutoOpenTaskPaneOnCreate`)
- Modify: `src/InkCraft.Excel/Styling/ExcelChartThemeStyler.cs` & `ExcelAuxAreaWriter.cs` & `ExcelStyleRollbackManager.cs` (Honor `DefaultFontFamily`, `HideDedicatedAuxSheet`, `StyleRollbackCapacity`)
- Modify: `src/InkCraft.Wps/src/ribbonHandlers.ts` (Replace EVERY `alert`/`confirm`/`prompt` with `wpsDialogBridge` + `settings.html` + `about.html` + `choice-dialog.html` + `export-dialog.html`; honor new `WpsInkCraftSettings` fields)

- [ ] **Step 1: Convert `TrendErrorDialog`, `AboutDialog`, `PocTaskPaneControl`, `trend-error.html`, `taskpane.html` to frameless WinUI 3.**
- [ ] **Step 2: Wire `InkCraftRibbon.cs`, `ribbonHandlers.ts`, and engine hooks (`DefaultFontFamily`, `HideDedicatedAuxSheet`, `StyleRollbackCapacity`, `ExportFileNameTemplate`, `SuccessFeedbackMode`) — removing ALL `MessageBox.Show` and `alert/confirm/prompt`.**
- [ ] **Step 3: Run full C# + WPS suites including the Zero-Legacy-Popup & Copy-Cleanliness guard -> confirm 100% GREEN and commit.**

---

### Task 6: Live Headless WPF Screenshot Visual Audit, Byte-Array `.xll` Verification & `InkCraft-Setup-0.1.0-m2.exe` Rebuild

**Files:**
- Modify: `docs/superpowers/poc-reports/m2-library-and-native-report.md` (Append Frameless WinUI 3 & Settings Center visual audit section)
- Rebuild: `installer/Output/InkCraft-Setup-0.1.0-m2.exe`

- [ ] **Step 1: Run headless STA PowerShell script loading `InkCraft.Excel.dll` via `Assembly.Load(byte[])` (exact Excel-DNA simulation), instantiate and render ALL 5 frameless WPF dialogs (`SettingsDialog`, `ChartWizardDialog`, `WinUiContentDialog` choice cards, `TrendErrorDialog`, `AboutDialog`) to PNG via `RenderTargetBitmap`, and visually inspect EVERY PNG with `read_file`.**
- [ ] **Step 2: Fix any visual spacing/clipping polish spotted in rendered screenshots, re-verify full MSTest + Vitest + `wps build`.**
- [ ] **Step 3: Recompile `installer/Output/InkCraft-Setup-0.1.0-m2.exe` (verify UTF-8 BOM + all new WPS HTML/JS files + 31 icons compressed), update report, commit, and perform final whole-branch review.**
