# 墨语 · InkCraft — 全项目 WinUI 3 设计系统、出版级图表标准与专业术语规范设计文档

- **日期**：2026-12-25
- **分支**：`phase2-m2-chart-library`（在 M2 合并入 `main` 前系统重构，杜绝打地鼠式局部补丁）
- **状态**：已获用户确认（选定 **方案 B：WinUI 3 Fluent 现代办公风** 默认色板；自然呈现别名，**禁用「俗称」字眼**）

---

## 1. 设计意图与目标（Intent & Why）

在 M2 功能全量闭环后，实机审视暴露出三类系统性体验短板：
1. **图表视觉与基准画板缺乏标准**：各绑定器散落硬编码高饱和旧色板，基准表裸写数据且图表落位随意；
2. **UI/UX 未成体系、未向 WinUI 3 靠拢**：4 个界面（墨语工作台、选型向导、趋势与误差线、插件设置）各自手写零散控件样式；选型向导仅为 3 列纯文本列表，缺乏选区智能感知、关键词检索、图标预览、结构示意与一键插入示例数据；
3. **术语与提示语专业度不一**：按钮文案、ScreenTip/SuperTip、状态提示散落各处，甚至残留 `"手动探活（测试编辑态 IC-E012）"` 等开发期词汇。

**核心目标**：建立全项目统一的 **单一事实源（Single Source of Truth）**，用自动化测试锁死以下四大支柱，实现 Excel WPF 与 WPS WebView 双宿主一致的 **WinUI 3 / Fluent 2** 桌面级产品质感。

### 非目标与反目标（Non-Goals / Anti-Goals）
- **非目标**：不引入 WinUI 3 / Windows App SDK 原生运行时重依赖（保持 `.NET Framework 4.8` + Excel-DNA 单文件打包、零 UAC、零联网与 Windows 10/11 全兼容）；不提前开发 M3「动态交互」功能组。
- **反目标**：严禁在单个图表或单个弹窗里打补丁式手写颜色/文案；严禁在任何用户可见界面保留 `"俗称"` 字样或 `"PoC"` / `"探活"` / `"测试编辑态"` 等开发期术语；严禁让 Excel 与 WPS 两端视觉割裂。

---

## 2. 方案对比与选定（Approaches）

| 方案 | 做法 | 权衡 | 结论 |
|---|---|---|---|
| 方案 1：仅微调现有 XAML / 基准表色值 | 逐个修改出错界面颜色和标签 | 治标不治本，极易再次打地鼠，双宿主迅速漂移 | 淘汰 |
| **方案 2（选定）：单一事实源令牌 + WinUI 3 共享控件库 + 统一术语词典** | 建立 `shared/design/design-tokens.json` 与 `shared/copy/terminology-glossary.json`，生成/驱动 Excel `WinUI3Theme.xaml`、WPS `winui3.css`、全量图表样式引擎、全量 Ribbon/UI 文案并用单测防回归 | 一次投入彻底固化标准，未来 M3 新界面天然继承 WinUI 3 质感与专业术语 | **采纳** |
| 方案 3：引入外部 WPF UI 库（如 WPF-UI / HandyControl） | 增加大型第三方 NuGet 依赖并打进 `.xll` | 显著增大 `.xll` 体积、可能与 Excel 宿主内其它插件产生程序集版本冲突且无法复用到 WPS | 淘汰 |

---

## 3. 四大系统支柱规格

### 支柱一：WinUI 3 / Fluent 2 统一 UI 设计系统（Excel WPF + WPS WebView 同源）
- **单一数据源**：`shared/design/design-tokens.json`（同时嵌入 `InkCraft.Core` 与导入 `InkCraft.Wps`）。
- **WinUI 3 视觉令牌**：
  - 表面层级：画布云母底 `#F3F3F3`（`LayerCanvas`）、浮层卡片 `#FFFFFF`（`LayerCard`）、次级面板 `#F9F9F9`（`LayerSubtle`）、1px 精细描边 `#E5E5E5` / 悬停 `#D1D1D1`。
  - 品牌强调色：Fluent 蓝 `#0067C0`（Default）、`#1975C5`（Hover）、`#005A9E`（Pressed）、浅蓝选中态底 `#EFF6FC`、左侧 3px 圆角指示条 `#0067C0`。
  - 状态语义色：成功 `#0F7B0F`（浅底 `#DFF6DD`）、警示 `#9D5D00`（浅底 `#FFF4CE`）、错误 `#C42B1C`（浅底 `#FDE7E9`）。
  - 字体与圆角阶梯：`Microsoft YaHei UI, Segoe UI Variable, Segoe UI`；Caption `11px`、Body `12.5px`、BodyStrong `13px SemiBold`、Subtitle `15px SemiBold`、Title `18px SemiBold`；控件圆角 `4px`、卡片圆角 `8px`、间距遵循 `4 / 8 / 12 / 16 / 20px` 栅格。
- **双宿主落地**：
  - Excel WPF：新建 `src/InkCraft.Excel/UI/WinUI3Theme.xaml` 统一封装 `WinUI3PrimaryButton`、`WinUI3SecondaryButton`、`WinUI3SubtleButton`、`WinUI3Card`、`WinUI3ListBox`（带左侧选中态 Accent Pill）、`WinUI3ComboBox`、`WinUI3TextBox`、`WinUI3ScrollViewer`、`WinUI3Badge`、`WinUI3InfoBar`，全部 4 个界面（`PocTaskPaneControl`、`ChartWizardDialog`、`TrendErrorDialog`、`SettingsDialog`）统一合并引用，并升级「关于墨语」为 WinUI 3 `AboutDialog.xaml`（告别简陋 `MessageBox`）。
  - WPS WebView：新建 `src/InkCraft.Wps/src/ui/winui3.css`，由 `taskpane.html`、`wizard.html`、`trend-error.html` 共同引用，视觉细节与 Excel WPF 保持像素级一致。

### 支柱二：重构「图表选型向导」（WinUI 3 智能交互工作台）
- **布局架构**（`880 × 580` WinUI 3 卡片式工作台）：
  1. **顶部栏**：标题 + **实时关键词搜索框**（同时匹配专业名称、英文术语与行业常用别名，如输入 `二八`、`进度条`、`蝴蝶`、`前后对比`、`KPI` 即时过滤全部图表）。
  2. **选区智能感知条（WinUI 3 InfoBar）**：自动探测当前表格选区维度（列数、有效行数、数值列分布），如 `"当前选区：3 列 × 12 行（1 分类列 + 2 数值列）"`，并自动对当前选区维度完全兼容的图表显示绿色 **`选区已匹配`** 徽章。
  3. **三段式主体**：
     - 左侧（分析目的导航列表，带 WinUI 3 左侧蓝条选中态 + 全部视图）；
     - 中间（场景分支 + **带 32px 图标缩略图的图表卡片列表**，每张卡片展示标准名、简明别名标签与选区匹配徽章）；
     - 右侧（专业详情面板：图标 + 专业名称 + 行业常用叫法标签 + 统计学适用说明 + **可视化列结构示例迷你表**（3–4 行标准样例预览） + 底部双操作按钮：**「基于当前选区生成」** 与 **「插入标准示例数据」**）。
- **双宿主一致**：Excel WPF (`ChartWizardDialog`) 与 WPS (`wizard.html` + `wizard.ts`) 均具备完整搜索、选区感知、迷你示例表与一键插入示例数据能力。

### 支柱三：WinUI 3 Fluent 现代出版级图表与基准画板标准
- **默认主题升级（方案 B：`fluent_modern`，兼容旧主题 ID 映射）**：
  - `fluent_modern`（**默认 · WinUI 3 Fluent 现代办公**）：`#0067C0`（Fluent 深蓝）、`#CA5010`（暖琥珀）、`#0F7B0F`（森林青）、`#744DA9`（紫韵）、`#038387`（深青）、`#6B7280`（冷石板灰）；告警红 `#C42B1C`；中性灰 `#D1D5DB` / `#E5E7EB`。
  - `editorial_slate`（**咨询期刊出版风**）：`#1B4965`（深石板蓝）、`#D96B43`（暖赤陶）、`#3A7D6C`（鼠尾草绿）、`#6C757D`、`#4A6FA5`、`#B5838D`；告警 `#C1121F`。
  - `academic_okabe`（**学术色盲友好 · Okabe-Ito**）：`#0072B2`、`#E69F00`、`#009E73`、`#56B4E9`、`#CC79A7`、`#D55E00`；告警 `#D55E00`。
  - *向后兼容*：`ThemeRegistry.GetTheme("ink_blue_orange")` 与现有设置自动平滑映射到 `fluent_modern`，不破坏任何旧用户 `settings.json` 或旧测试。
- **出版级图表样式规范（由 `design-tokens.json` 驱动，彻底消灭硬编码色值）**：
  - 字体与字号：中文 `Microsoft YaHei UI` / 西文数字等宽清晰；标题 `13pt Bold #1A1D21`、副标题/轴标题 `9.5pt #5C6672`、刻度与数据标签 `9pt #424A53`。
  - 极简图框：纯白画布 `#FFFFFF`、极淡卡片描边 `0.75pt #E5E7EB`、极细水平虚线网格 `0.5pt #EAECEF`、隐藏次要刻度线、图例置顶无边框。
  - 语义配色标准化：
    - **坡度图**：上升 `#0067C0`（Fluent 强调蓝）/ 下降 `#CA5010`（暖琥珀）/ 持平 `#9CA3AF`（中性灰），避免刺眼高饱和纯红绿。
    - **子弹图**：3 档冷灰背景 `#D6DCE5` / `#E5EAF0` / `#F3F5F8` + Fluent 深蓝实际柱 `#0067C0` + 警示红目标竖标 `#C42B1C`（且误差线宽按 `Math.Max(1e-6, axisMax * 0.0001)` 自适应，顺手消除微小数轴失真）。
    - **仪表盘**：克制现代三段色 `#D13438`（警戒）/ `#EAA300`（关注）/ `#107C10`（达标）+ 碳黑指针 `#1F2328` + 标题明确展示实测值与达标率。
    - **华夫饼**：10×10 现代微图（高亮 `#0067C0`、底格 `#E8ECF1`、纯白 1.5pt 间距线，带完整标题与百分比标注，落位同时避开用户行与列）。
- **基准工作表画板排版标准（`M2_全图库与原生增强`）**：
  - 顶部统一出版级标题横幅（深蓝左 Accent 标条 + 14pt 标题 + 9.5pt 说明副标题）；
  - 左侧数据区采用统一数据表样式（浅灰蓝表头 `#EFF4F9` + 底部 `#0067C0` 1.5pt 标线 + 数据行斑马底纹 + 标准列宽与数字千分位/百分比格式）；
  - 右侧图表画板严格按 **2 列标准栅格**（每张标准图 `460 × 280 pt`，固定 `18 pt` 水平/垂直间距）整齐排布，零重叠、零歪斜、零随意裸坐标。

### 支柱四：全项目专业术语与微文案规范库（`shared/copy/terminology-glossary.json`）
- **单一词典规范**：覆盖全部 5 大功能分组、31 个功能区控件、17 款内置图表及常见原生图表：
  - **严格禁止词汇黑名单（自动化测试锁死）**：禁止出现 `"俗称"`、`"探活"`、`"测试编辑态"`、`"交付关于"`（统一为 `"交付与关于"`）、`"PoC"`（在面向用户的 UI 中彻底清除）。
  - **专业命名 + 自然括号别名规范**：
    - 功能区分组：`原生增强`、`统计图表`、`衍生图表`、`规范校验`、`交付与关于`
    - 规范校验按钮：`墨语工作台`、`样式提纯`（一键去噪）、`主题配色`、`量级缩写`（K/M 单位减负）、`撤销样式`
    - 原生增强按钮：`纵轴归零`、`条形逆序`、`趋势误差`、`次轴同色`
    - 图表专业名与自然别名（用于选型向导、工作台下拉与 SuperTip）：
      - `帕累托图（排列图 / 二八图）`
      - `单值-移动极差控制图 (I-MR)`
      - `频数直方图（分布图）`
      - `箱线图（箱形图 / 四分位图）`
      - `项目甘特图（进度排期图）`
      - `哑铃图（前后差值对比图）`
      - `旋风图（蝴蝶图 / 对称条形图）`
      - `四象限散点图（波士顿矩阵图）`
      - `棒棒糖图（火柴杆图）`
      - `坡度图（两期趋势对比图）`
      - `阶梯折线图（分档跳变图）`
      - `子弹图（KPI 靶心绩效图）`
      - `半圆仪表盘（达成率刻度图）`
      - `不等宽柱形图（Marimekko / 市场格局图）`
      - `华夫饼微图（十宫格进度图）`
      - `南丁格尔玫瑰图（极区周期图）`
      - `小倍数面板图（多子图联动）`
  - **SuperTip 统一四要素结构**：`【定位】一句话说明统计学/可视化用途` + `【数据结构】明确所需列与顺序` + `【规范保障】自动处理的专业细节`。

---

## 4. 验收标准

1. **单一事实源校验测试**：C# MSTest + WPS Vitest 新增测试校验 `design-tokens.json`、`terminology-glossary.json`、所有 XAML/HTML/Ribbon XML 中零黑名单词汇（`"俗称"` / `"探活"` / `"测试编辑态"` / `"交付关于"`），且 Excel/WPS 31 枚图标与术语 100% 对齐。
2. **实机视觉验证**：在 Live Excel 2024 重新生成 `tests/fixtures/InkCraft_Benchmark.xlsx`（`M2_全图库与原生增强`），导出 300 DPI 高清 PNG（Slope、Bullet、Gauge、Panel、Native Combo 及整页画板概览）并逐张目视审查确认达到出版级观感。
3. **双宿主完整构建与安装包**：`dotnet build` 0 警告 0 错误、全部 MSTest & Vitest 全绿、重新编译 `installer/Output/InkCraft-Setup-0.1.0-m2.exe` 并通过独立 `pro` 审查。
