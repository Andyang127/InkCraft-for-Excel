# 墨语 · InkCraft v0.1.0 (Phase 3 / M3) 正式发布验收报告

- **分支**：`phase3-m3-dynamic-and-release`
- **发布版本**：`v0.1.0`
- **开源协议**：MIT（纯本地离线、零提权、零遥测）
- **目标宿主**：Microsoft Excel 2016–365（32/64 位 `.xll`） & WPS 表格 12（离线 JS 加载项）

---

## 一、M3「动态交互」核心交付与双宿主架构

### 1. 同构规则核心（C# + TypeScript 100% 一致）
- 共享基准用例：[m3-dynamic.json](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/shared/test-cases/m3-dynamic.json)
- 规则引擎：[DynamicInteractionRules.cs](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/src/InkCraft.Core/Dynamic/DynamicInteractionRules.cs) / [dynamicInteractionRules.ts](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/src/InkCraft.Wps/src/dynamic/dynamicInteractionRules.ts)
- 双宿主执行服务：[ExcelDynamicInteractionService.cs](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/src/InkCraft.Excel/Dynamic/ExcelDynamicInteractionService.cs) / [wpsDynamicInteractionService.ts](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/src/InkCraft.Wps/src/dynamic/wpsDynamicInteractionService.ts)

| 功能按钮 | 控件 ID | 工程实现亮点与红线守卫 |
| --- | --- | --- |
| **绑定超表** | `ic_btn_bind_table` | 将连续数据区转换为原生超级表（`ListObject`）或无损复用已有超表；前置拦截保护工作表（`IC-E004`）与合并单元格（`IC-E003`）。 |
| **动态名称** | `ic_btn_dyn_name` | 按列数据类型自动生成基于非易失 `INDEX+MATCH`（数值列 `9E+307`、文本列 `REPT("座",255)`）的工作表级名称，**零易失 `OFFSET`**；异常时整组回滚。 |
| **控件联动** | `ic_btn_ctrl_link` | 采用 Excel 2016–365 与 WPS 100% 通用原生数据验证下拉列表（`xlValidateList`）+ `INDEX+MATCH` 实时公式驱动联动柱图，切换下拉框实时重算。 |
| **空值断点** | `ic_btn_na_break` | 仅在安全留白区生成非破坏性 `IF(ISERROR(...),...,IF(OR(ISBLANK(...),...=""),NA(),...))` 镜像列，**零修改原数据与原公式**；提供「保留公式错误值 / 一并转 `#N/A`」WinUI 3 选卡；自动拦截非二维折线/散点图（`IC-E006`），并对 Excel 2016 永久版输出 `IC-W001` 降级提示。 |

### 2. 双宿主「安全删除与区域微图清理」
- 引擎原语：`ExcelChartRefreshEngine.DeleteManagedObjectOrGroup` / `ClearRangeVisual` 与 WPS `deleteWpsManagedObjectOrGroup` / `clearWpsRangeVisual`。
- 工作台交互：
  - Excel [PocTaskPaneControl.xaml](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/src/InkCraft.Excel/TaskPane/PocTaskPaneControl.xaml)：选中受控图表（含 `panel` / `I-MR` 图组）时展示 `WinUiDangerButton`（二次 WinUI 3 破坏性确认弹窗），同步删除整组图表及关联辅助区且绝不误删无关图表；检测到 `_InkCraft_Range_*` 时展示「受控区域微图管理」卡片支持一键整区安全清除。
  - WPS [taskpane.html](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/src/InkCraft.Wps/taskpane.html)：采用无边框工作台内联确认条（`deleteManagedConfirm` / `clearRangeConfirm`），零弹窗干扰。

### 3. 全量 6 分组 Ribbon 激活与 35 枚 Fluent Light 图标
- `shared/rules/ribbon-config.json` 已切换至 `"activeMilestone": "M3"`，并通过 `"excludedControlIds": ["ic_btn_audit_pane"]` 保留统一「墨语工作台」入口。
- 新增 4 枚高对比度 Fluent Light 图标（`bind_table.png`、`dyn_name.png`、`ctrl_link.png`、`na_break.png`），总计 **35 枚 Ribbon 图标 + 品牌 Logo + 多尺寸 `inkcraft.ico`**。
- Excel 与 WPS 全部 35 个控件均补齐专业 `screentip` + `supertip` 文案，零禁用词。

---

## 二、全面自动化与实机 COM 验证证据

| 验证项 | 命令 / 载体 | 结果 |
| --- | --- | --- |
| **.NET Release 构建 & `.xll` 打包** | `dotnet build InkCraft.sln -c Release --no-restore` | **0 警告，0 错误**（32/64 位 `.xll` 打包完成） |
| **.NET 核心单元测试（MSTest）** | `dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj -c Release --no-build` | **97 / 97 通过**（含 `M3DynamicInteractionTests`） |
| **TypeScript 类型检查 & WPS 打包** | `npm --prefix src/InkCraft.Wps run typecheck && npm --prefix src/InkCraft.Wps run build` | **0 错误**，产出 35+1 图标离线包 `dist/` |
| **WPS 全量单元测试（Vitest）** | `npm --prefix src/InkCraft.Wps test` | **32 / 32 文件，100 / 100 用例通过** |
| **WPS 34 回调严格 `this` 沙箱测试** | `uiWinUI3AndCopyGuard.test.ts`（模拟 WPS 12 `nativex.dll`） | **34 / 34 Ribbon `onAction` 零 `Illegal invocation`**，零 `0.1.0-m2` 残留 |
| **Excel 6 枚无边框 WPF 弹窗渲染** | `render-winui3-audit.ps1`（模拟 Excel-DNA `byte[]` 加载） | **6 / 6 全部渲染正常** |
| **实机 Excel 2024 COM 端到端验证** | `verify-m3-live-excel.ps1`（Excel `16.0 Build 18526`） | **6 / 6 实机场景全过**：`BindTable` 建表与复用、`CreateDynamicNames` 非易失 `INDEX+MATCH`、`CreateControlLinkedChart` 下拉联动、`ApplyNaBreakMirror`（`IC-E006` + `DisplayBlanksAs=1` + 源单元格零篡改 + `IC-W001`）、`DeleteManagedObjectOrGroup`（3 图面板整组删除且保留无关用户图）、`ClearRangeVisual`（华夫饼命名区与条件格式整区清除） |
| **v0.1.0 正式安装包编译** | `ISCC.exe installer\InkCraft.iss`（Inno Setup 6.7.3） | **编译成功（1.859s）** |

> 注：本环境因区域策略限制外部 `invoke_subagent` 返回 `HTTP 400`，本阶段已由作者端完成逐文件代码审阅、34 回调严格 `this` 沙箱守卫及实机 Excel 2024 COM 全链路验证。

---

## 三、v0.1.0 正式安装包产物

- **文件路径**：[InkCraft-Setup-0.1.0.exe](file:///c:/Users/Mr.yang/source/repos/PC%20%E8%BD%AF%E4%BB%B6%E6%8B%93%E5%B1%95/%E5%A2%A8%E8%AF%AD%E8%A1%A8%E6%A0%BC%E5%A2%9E%E5%BC%BA/installer/Output/InkCraft-Setup-0.1.0.exe)
- **文件大小**：`3,309,556` 字节（约 3.16 MB）
- **SHA-256**：`730A0E2FD0F0556BC6E02E0D9A21D73D78168CB37F4D423F7209101969202D28`
- **安装特性**：零 UAC 用户态安装、全简体中文向导、Win11 开始菜单卸载入口、同版本重装/卸载选项、完整保留原有 `OPEN = /A "FormulaUDF.UDF"` 注册项、自动生成 WPS 离线插件清单并零触碰 `oem.ini`。
