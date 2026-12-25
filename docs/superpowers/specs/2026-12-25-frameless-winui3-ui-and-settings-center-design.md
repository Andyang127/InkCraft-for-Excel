# 墨语 · InkCraft — Frameless WinUI 3 UI 体系、统一弹窗服务与完整设置中心设计规格

- **日期**：2026-12-25
- **分支**：`phase2-m2-chart-library`
- **适用宿主**：Microsoft Excel 2016–365（C# / .NET Framework 4.8 WPF + Excel-DNA 1.8.0，零外部 UI NuGet 依赖）与 WPS 表格（TypeScript + WebView JSAPI）

## 1. 设计目标（根治“打地鼠”，建立全软件统一标准）

1. **全软件无边框 WinUI 3 窗口壳体（Frameless Modern Chrome）**：
   - Excel 全部 WPF 窗口弃用传统 Windows 白/灰系统标题栏，统一采用 `WindowStyle="None"` + `WindowChrome` + Win11 DWM 原生圆角（`DWMWA_WINDOW_CORNER_PREFERENCE = 2`）与精细 1px 边框（`DWMWA_BORDER_COLOR`），内嵌一体化 Fluent 标题栏（品牌图标 + 标题 + 原生手感的悬停红底 `✕` 关闭按钮 + 拖拽移动 + `Esc` 关闭 + 自动居中于 Excel 主窗口）。
   - WPS 全部 WebView 弹窗页面与侧边工作台采用无缝一体化顶栏与 `winui3.css` 统一布局。
2. **全量 WinUI 3 Fluent 2 控件模板（告别老旧 Win7/Aero 控件）**：
   - 完整重写 .NET 4.8 WPF 与 WPS CSS 同构控件模板：`ComboBox`（圆角浮层下拉菜单与矢量箭头）、`ToggleSwitch`（药丸开关）、`CheckBox`、`RadioButton`、`ScrollBar`（细长圆角滑块，无老式上下箭头）、`SearchBox`（内嵌搜索图标 + 水印占位符 + 一键清除）、`SettingsCard`（左图标 + 标题/说明 + 右控件标准 Win11 设置行）、`SegmentedControl`（分段选项卡）。
3. **100% 清零 `MessageBox.Show` 与 `alert/confirm/prompt`**：
   - Excel 端建设统一 `WinUiDialogService`：无边框 `WinUiContentDialog`（支持消息提示、危险/常规二次确认、可视化选项卡片如 `K/M`、`hv/vh`、`I/I-MR`）+ 轻量非阻断浮层 `WinUiToastWindow`（成功操作默认浮层自动消失，可在设置页切换为显式弹窗）。
   - WPS 端补齐独立无边框风格 HTML 对话框（`settings.html`、`about.html`、`choice-dialog.html`、`export-dialog.html`）与轻量浮层，彻底移除全部 30 处 `alert/confirm/prompt`。
   - **自动化测试红线**：全仓源码扫描强制断言生产代码中 `MessageBox.Show`、`alert(`、`confirm(`、`prompt(` 计数均为 **0**。
4. **完整的 WinUI 3 多分区「插件设置中心」（Excel + WPS 双端对等，零空壳项）**：
   - 采用 Windows 11 设置页经典 **左侧 `NavigationView`（5 大分区）+ 右侧 `SettingsCard` 卡片组** 架构（`780×540` 无边框窗口）：
     1. **外观与图表**：默认出版级色板（含实时 6 色块预览条）、默认画布尺寸预设、默认图表字族、建图自动套用样式提纯（`ToggleSwitch`）、默认显示数据标签（`ToggleSwitch`）。
     2. **数据与安全**：默认辅助区托管位置、包含筛选隐藏行（`ToggleSwitch`）、自动隐藏 `_InkCraft_Data` 辅助表（`ToggleSwitch`）、样式回滚历史栈深度（5/10/20 步）。
     3. **导出与交互**：默认高清 PNG 分辨率（150/300/600 DPI）、默认导出格式（PNG / EMF）、导出文件命名模板（带实时文件名预览）、操作成功反馈方式（轻量浮层 / 确认弹窗）、建图后自动展开墨语工作台（`ToggleSwitch`）。
     4. **诊断与维护**：滚动日志级别（Error / Warn / Info）、配置与日志目录展示、「打开日志文件夹」、「复制脱敏诊断信息」、危险操作区「恢复全部默认设置」（二次确认）。
     5. **关于墨语**：品牌徽标、版本号、纯本地离线零联网隐私承诺卡片、作者与 MIT 开源协议。
   - **每项设置均真实接入引擎与 UI 行为**，且 `settings.json` 保持 `SchemaVersion = 1` 向前向后完全兼容。
5. **全新升级的无边框「智能图表选型向导」（`960×640`）**：
   - 一体化无边框顶栏 + 带放大镜/占位提示/一键清除的 `SearchBox`；
   - 智能选区信息栏 + 分段筛选（`全部图表` / `当前选区可直接生成`）；
   - 右侧详情面板内置 **17 款图表高清矢量结构示意图（`160×96`）**、自然别名标签、数据结构要求、迷你标准示例表预览，以及「插入标准示例数据」「插入示例并立即生成」「基于当前选区生成」流畅闭环。

## 2. 视觉渲染实机验收（绝不盲改 UI）

- 使用 headless STA PowerShell + WPF `RenderTargetBitmap` 将全部新建/重构的无边框 WPF 窗口（`SettingsDialog`、`ChartWizardDialog`、`WinUiContentDialog`、`TrendErrorDialog`、`AboutDialog`）渲染为高清 PNG，并通过 `read_file` 逐张人工级视觉自检，确认圆角/标题栏/色块预览/开关/下拉框/示意图零裁切、零重叠。

## 3. 安全与兼容性红线

- 零外部 UI NuGet 依赖（`.xll` 保持自包含单文件）、零联网请求、零 UAC 提权、不强杀 Excel/WPS 进程、保留既有 `OPEN` / `FormulaUDF` 配置、完全兼容旧版 `settings.json` 与 `ink_blue_orange`/`business_slate` 主题 ID。
