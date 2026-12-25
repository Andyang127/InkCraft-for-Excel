# 墨语 · InkCraft — Phase 2 (M2: Full 17-Chart Library, WinUI 3 Design System & Publication Standard) 实机验证报告

- **里程碑版本**：`v0.1.0-m2`（Branch `phase2-m2-chart-library`）
- **验证宿主**：Microsoft Excel 2024 (x64, Live COM `-STA`) + WPS 表格 JSAPI（30 套 Vitest 全量仿真 + 31 枚 Fluent Light `getImage="GetImage"` 图标包校验）
- **安装包产物**：`installer/Output/InkCraft-Setup-0.1.0-m2.exe`（UTF-8 BOM `EF BB BF`，Inno Setup 6.7.3 Unicode，零 UAC 提权）

## 1. 设计系统与专业术语单一事实来源（Single Source of Truth）

1. **视觉令牌（`shared/design/design-tokens.json` & `shared/rules/themes.json`）**：
   - 默认主题升级为浅色通透的 **WinUI 3 Fluent Light (`fluent_modern`)**：主色天青蓝 `#2B88D8`、辅色暖珊瑚橙 `#E5874F`、第三色薄荷绿 `#3AA886`、柔和紫 `#8B72BE`、湖水青 `#38A6B8`、中性灰 `#8A96A3`、告警珊瑚红 `#D9535F`；同步提供 `editorial_slate` 与 `academic_okabe` 两套出版/无障碍主题，并对历史 `ink_blue_orange` / `business_slate` ID 提供完全向后兼容映射。
   - 出版级图表骨架参数统一由 `DesignTokens` 驱动：字族 `Microsoft YaHei UI`，卡片细边框 `#E6EBF1` (`0.75pt`)，淡雅网格线 `#EBF0F5` (`0.5pt` 虚线)，标准卡片尺寸 `460×280pt`，网格间距 `18pt`。
2. **WinUI 3 Fluent 2 界面体系**：
   - Excel WPF 全部 5 处界面（`ChartWizardDialog`、`SettingsDialog`、`TrendErrorDialog`、`AboutDialog`、`PocTaskPaneControl`）统一继承纯 .NET 4.8 `WinUI3Theme.xaml`（零外部 UI NuGet 依赖）。
   - WPS WebView 全部 3 处界面（`wizard.html`、`trend-error.html`、`taskpane.html`）统一继承同构 `winui3.css`。
3. **专业术语与 UX 功能区顺序（`shared/copy/terminology-glossary.json`）**：
   - 5 大功能分组按「原生增强 → 统计图表 → 衍生图表 → 规范校验 → 交付与关于」及组内从左到右高频 UX 工作流排序；
   - 术语采用「专业标准名 + 括号自然别名」规范，自动化测试门禁确保全量 UI / Ribbon / 文档表面零出现违禁词或开发态文案。
   - 31 枚功能区 PNG 图标与 `inkcraft.ico` 全部按 Fluent Light 浅色色板重新生成并同步内嵌至 Excel `.xll` 与 WPS `dist/images/`。

## 2. 全量 17 款规格书图表达成与实机视觉验收（Excel 2024 Live COM）

| 分类 | 图表 | 里程碑 | 架构与核心护栏 |
|---|---|---|---|
| 统计图表 (4) | 排列图 (Pareto)、直方图 (COUNTIFS)、箱线图 (Tukey)、控制图 (SPC I-MR / 3σ) | M1 | 单源表脏检测 + 无损事务刷新 |
| 衍生图表 (5) | 甘特图、哑铃图、旋风图、四象限图、棒棒糖图 | M1 | 角色保护换肤 + 20 槽位 LRU 样式回滚 |
| 衍生图表 (8) | **坡度图 (Slope)**、**阶梯图 (Step hv/vh)**、**子弹图 (Bullet)**、**仪表盘 (Gauge)**、**不等宽柱 (Mekko)**、**华夫饼 (Waffle)**、**南丁格尔玫瑰 (Rose)**、**面板图 (Panel)** | M2 | 全 17 款图表 100% 闭环 |

### 300 DPI 实机视觉验收（Excel 2024）
1. **坡度图 (`slope`)**：采用 Fluent 语义色（上升 `#2B88D8`、下降 `#E5874F`、持平 `#A3AEB9`），左端数据标签自动靠左 (`-4131`)、右端靠右 (`-4152`)，零文字压线。
2. **阶梯图 (`step`)**：支持 `step-after (hv)` 与 `step-before (vh)`，$n$ 点展开为 $2n-1$ 个直角节点，线型清晰锐利。
3. **子弹图 (`bullet`)**：主轴 3 段浅冷灰阶 (`#D9E1EA`/`#E8EEF5`/`#F4F7FA`) 实时 `=MAX(0,...)` 公式 + 次轴实际值细柱 (`#2B88D8`) + 自适应宽度 `max(1e-6, axisMax × 0.0001)` 珊瑚红目标标尺 (`#D9535F`)，并隐藏冗余顶部次坐标轴，300 DPI 视觉干净利落。
4. **仪表盘 (`gauge`)**：柔和三段色环 (`#E47A82` / `#F0B96B` / `#58B99B`) + 炭灰指针 (`#2C3540`)，越界输入触发钳位与 `IC-W001` 提示。
5. **华夫饼 (`waffle`, `RangeVisual`)**：采用天青蓝 `#2B88D8` 与极浅灰 `#EBF0F5` 矩阵，自动避让原数据区行高列宽并注册命名区域 `_InkCraft_Range_<id>`。
6. **面板图 (`panel`, `ChartGroup`)**：4 区域子图按 `fluent_modern` 顺序着色，严格锁定全局统一纵轴 `[24, 79]`，实机无缝排列于 2 列网格下方并与左右边界精确对齐。

## 3. 「原生增强」4 项工具实机验证

1. **纵轴归零 (`OnZeroYAxis`)**：拒绝 3D、100% 堆积、对数轴及无数值轴图表（`IC-E006`）；全正值置 `MinimumScale = 0`，全负值经确认后置 `MaximumScale = 0`，混合值安全跳过。
2. **条形逆序 (`OnBarReverse`)**：仅允许 2D 条形图；置 `xlCategory.ReversePlotOrder = true`，含负值时自动移置标签至 `Low (-4134)` 避免遮挡。
3. **趋势误差 (`OnTrendOrErrorBar`)**：WinUI 3 双模式对话框，趋势线前置校验 Log/Exp/Power 定义域（`IC-E011`），误差线支持 2D 堆积图，跳过全部辅助系列。
4. **次轴同色 (`OnSecondaryAxisColor`)**：跳过辅助角色系列，实机精准同步主轴天青蓝 (`#2B88D8`) 与次轴珊瑚橙 (`#E5874F`)。

## 4. 智能「图表选型向导」与基准仪表板

- **智能选型向导**：900×610 WinUI 3 工作台（Excel WPF + WPS HTML 双端同构），内置关键词/自然别名即时检索、实时选区列结构兼容度评估徽章、32px 图标缩略图、迷你标准示例表预览，以及「插入标准示例数据」与「基于当前选区生成」双主操作。
- **出版级基准仪表板**：`tests/fixtures/InkCraft_Benchmark.xlsx` 的 `M2_全图库与原生增强` 工作表已重建为标准出版级仪表板（浅蓝横幅标题、斑马纹标准化数据卡片、严格 2 列 `460×280pt` + `18pt` 间距图表网格），并剥离 `xl/workbook.xml` 中的 `<x15ac:absPath .../>`。
- **安全合规确认**：纯本地离线，零联网请求，零管理员提权，保留宿主既有 `OPEN` / `FormulaUDF` 插件。

## 5. 全软件无边框 WinUI 3 视觉体系与独立设置中心实机渲染验收

- **无边框窗口壳体 (`Win11WindowChrome` + `WinUiTitleBar`)**：Excel 全部 WPF 窗口统一采用 `WindowStyle="None"` + `WindowChrome` + Win11 DWM 原生圆角 (`DWMWA_WINDOW_CORNER_PREFERENCE = 2`) 与精细外框（零 `AllowsTransparency` 模糊风险，Win10 自动优雅降级），内嵌品牌图标、标题徽章与红底悬停 `✕` 关闭按钮，支持拖拽、`Esc` 关闭及自动居中于 Excel 主窗口。
- **全量 WinUI 3 控件模板 (`WinUI3Theme.xaml` & `winui3.css`)**：完整重写 `ComboBox`（圆角浮层下拉菜单）、`ToggleSwitch` 药丸开关、`CheckBox`/`RadioButton`、现代细长双方向 `ScrollBar`、带放大镜与水印占位符的 `SearchBox`、`SettingsCard` 与分段选项卡 `SegmentedRadio`；并修复 Microsoft YaHei UI 在 `12.5px` 半像素下中文「一」字形溢出问题（统一整数 `12px`）。
- **100% 清零旧系统原生弹窗（自动化门禁锁死）**：Excel 全面切换至无边框 `WinUiContentDialog`（含可视化选项卡片如 `K/M`、`hv/vh`、`I/I-MR`）与非抢焦浮层 `WinUiToastWindow`；WPS 补齐独立 `settings.html`、`about.html`、`choice-dialog.html`、`export-dialog.html`。全仓扫描验证 **0 处 `MessageBox.Show`**、**0 处 `alert()` / `confirm()` / `prompt()`**。
- **完整 5 分区 WinUI 3「插件设置中心」与精排「关于墨语」**：Excel（`790×560`）与 WPS（`800×570`）双端对等提供「外观与图表（含实时 6 色块预览）」「数据与安全」「导出与交互（含命名模板实时预览）」「诊断与维护」「关于墨语（54px 品牌主标、版本/MIT 徽章、三栏离线隐私信任卡、作者与开源复制卡、脱敏诊断框）」。
- **无头 WPF 离屏渲染截图验收（Excel-DNA `Assembly.Load(byte[])` 仿真）与 Win11 桌面实机核验**：全部 6 张 Excel 无边框窗口（`WS_CAPTION=False`、`NonClientMargins=(0,0,0,0)`、Win11 DWM 单层圆角细描边）及宿主右上角锚定 `WinUiToastWindow` 均实机截屏验证零裁切、零双边框、零字形瑕疵。

## 6. M2 全量审核与鲁棒性加固闭环

- **全量设置项真实链路打通**：`AutoOpenTaskPaneOnCreate`、`IncludeHiddenRows`、`StyleRollbackCapacity`、`DefaultFontFamily`、`ShowDataLabelsByDefault`、`AutoApplyPolishOnCreate` 均已双端（Ribbon + 侧边工作台 + 辅助区写入器 + 选型向导）全量生效；默认引擎主题统一收口至 `fluent_modern`。
- **图表引擎鲁棒性**：整列/整行超大选区（如 `A:B` 104 万行）在读取 `.Value2` 前按 `UsedRange` 自动收敛防 OOM；所有建图/报错/刷新提示均输出中文规范图名；`spc_mr` 与 `panel` 刷新给出明确引导。
- **WPS 12 深度适配与全量按钮验证**：升级为无外框停靠一体化 Pivot 工作台（`工作台` | `设置` | `关于` + 内置轻提示），`ShowDialog` 页面去除双重标题条，跨窗通信优先使用 WPS 官方 `PluginStorage`，严禁拆离原生 C++ 方法调用（根治 `nativex.dll` `Illegal invocation`），全部 31 个 Ribbon 按钮在 Excel 与 WPS 双端均配齐完整 `screentip` + `supertip`。
- **最终自动化门禁**：`.NET Release` 构建 0 警告 0 错误，C# MSTest **94 / 94 通过**；WPS `tsc --noEmit` 0 错，Vitest **30 个文件 / 91 / 91 通过**，30 个 WPS 按钮严格 `this` 沙箱冒烟 0 异常。
