# 墨语 · InkCraft — Phase 2 (M2: Full 17-Chart Library, Native Enhancements & Chart Wizard) 实机验证报告

- **里程碑版本**：`v0.1.0-m2`（Branch `phase2-m2-chart-library`）
- **验证宿主**：Microsoft Excel 2024 (x64, Live COM `-STA`) + WPS 表格 JSAPI（27 套 Vitest 全量仿真 + 31 枚 `getImage="GetImage"` 图标包校验）
- **安装包产物**：`installer/Output/InkCraft-Setup-0.1.0-m2.exe`（UTF-8 BOM `EF BB BF`，Inno Setup 6.7.3 Unicode，零 UAC 提权）

## 1. 全量 17 款规格书图表达成清单（Excel + WPS 双宿主）

| 分类 | 图表 | 里程碑 | 架构与核心护栏 |
|---|---|---|---|
| 统计图表 (4) | 排列图 (Pareto)、控制图 (SPC I-MR / 3σ)、直方图 (COUNTIFS)、箱形图 (Tukey) | M1 | 均支持单源表脏检测与无损事务刷新 |
| 衍生图表 (13) | 甘特图、哑铃图、旋风图、四象限、棒棒糖 | M1 | 角色保护换肤 + 20 槽位 LRU 样式回滚 |
| 衍生图表 (M2 新增绑定 8) | **坡度图 (Slope)**、**阶梯图 (Step hv/vh)**、**子弹图 (Bullet)**、**仪表盘 (Gauge)**、**不等宽柱 (Mekko)**、**华夫饼 (Waffle)**、**南丁格尔玫瑰 (Rose)**、**面板图 (Panel)** | M2 | 全 17 款图表 100% 闭环 |

### 关键实机验证结果（Excel 2024 Live COM）
1. **坡度图 (`slope`)**：3 项对比（上升/下降/持平）自动着语义绿/红/灰，支持脏检测与增行刷新。
2. **阶梯图 (`step`)**：支持 `step-after (hv)` 与 `step-before (vh)`，$n$ 点精确展开为 $2n-1$ 个直角节点。
3. **子弹图 (`bullet`)**：实机验证捕获 Excel 2024 禁止 `xlBarStacked + xlXYScatter` (`0xB0D70194`) 后，统一采用双宿主安全结构（主轴 3 段灰阶 `xlBarStacked` 实时 `=MAX(0,...)` 公式 + 次轴 `xlBarClustered` 实际值细柱 + 目标值透明柱误差线垂直标尺），实机导出 300 DPI PNG (`1625×1425 px`) 像素清晰对齐。
4. **仪表盘 (`gauge`)**：输入 `125`（范围 `[0, 100]`）成功钳位至 100% 并返回 `IC-W001` 警告。
5. **华夫饼 (`waffle`, `RangeVisual`)**：默认写入 `_InkCraft_Data`；同表放置时实机落位于 `$A$27:$J$37`（强制位于原 `UsedRange` 第 24 行下方至少 2 个空行），彻底保护用户数据行高，并自动注册命名区域 `_InkCraft_Range_<id>`。
6. **面板图 (`panel`, `ChartGroup`)**：3 子图组共享同一 `groupId` 与 `memberIds`，全部子图严格锁定全局统一纵轴 `[10, 80]` 与横轴 `[1, 3]`，实机无缝拼接导出 150 DPI 组合图 (`838×692 px`)。

## 2. 「原生增强」4 项工具实机与规则验证

1. **Y 轴归零 (`OnZeroYAxis`)**：
   - 拒绝 3D 图表、100% 堆积图、对数坐标轴及无直角数值轴图表（`IC-E006`）；
   - 全正值设 `MinimumScale = 0`（实机 `min=0`）；全负值弹确认后设 `MaximumScale = 0`；混合正负值与全零安全跳过不破坏原轴。
2. **条形图倒序 (`OnBarReverse`)**：
   - 仅允许 2D 水平条形图（`IC-E006`）；设置 `xlCategory.ReversePlotOrder = true`，绝不误设 `xlValue.TickLabelPosition = High`；实机含负值数据自动置 `xlCategory.TickLabelPosition = -4134 (Low)` 防遮挡。
3. **趋势线 / 误差线 (`OnTrendOrErrorBar`)**：
   - 趋势线拒绝 3D 与全部堆积图（`IC-E006`），并对 Log ($X>0$)、Exp ($Y>0$)、Power ($X>0 \land Y>0$) 执行前置定义域校验（`IC-E011`）；
   - 误差线允许 2D 堆积图（拒绝 3D/饼图/雷达图）。
4. **次轴同色 (`OnSecondaryAxisColor`)**：
   - 无次坐标轴返回 `IC-E006`；自动跳过辅助角色系列（`transparentSpacer`/`thresholdBand`/`referenceLine`/`labelHelper`/`outlier`），实机同步主轴蓝 (`0xB4771F`) 与次轴橙 (`0x0E7FFF`)。

## 3. 交互式「选型向导」与 31 枚 M2 功能区图标激活

- **选型向导**：基于共享 `shared/decision-tree/decision-tree.json`（7 大分析目的 × 全分支），提供 WPF (`ChartWizardDialog`) 与 WPS (`wizard.html` + `wizard.js`) 交互窗口，展示所需列结构并支持墨语 17 款图表一键生成。
- **功能区激活 (`activeMilestone: "M2"`)**：完整显示 5 大 M2 分组（原生增强、统计图表、衍生图表、规范校验、交付关于），隐藏 M3「动态交互」分组，零灰置占位。
- **31 枚全量图标**：Excel 内嵌 31 枚 PNG 资源（`getImage="GetButtonImage"`）；WPS 全部 31 枚控件严格走动态 `getImage="GetImage"` 映射至 `dist/images/*.png`。

## 4. 基准文件与安全合规确认

- `tests/fixtures/InkCraft_Benchmark.xlsx` 已新增 `M2_全图库与原生增强` 工作表并剥离 `xl/workbook.xml` 中的 `<x15ac:absPath .../>`。
- 纯本地离线，零联网请求，零管理员提权，保留宿主既有 `OPEN` / `FormulaUDF` 插件。
