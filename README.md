# 墨语 · InkCraft (`v0.1.0`)

> **墨语 · InkCraft**｜Microsoft Excel (2016–365) & WPS 表格专业图表增强工具集

* **纯本地离线运行**：零联网请求 · 零遥测埋点 · 零数据上传
* **免管理员用户态部署**：零 UAC 提权，自动探测 Excel 32/64 位，完整保留用户既有插件，零触碰 WPS `oem.ini`
* **开源仓库**：[https://github.com/Andyang127/InkCraft-for-Excel](https://github.com/Andyang127/InkCraft-for-Excel) · **协议**：MIT（详见 [LICENSE](./LICENSE) 与 [THIRD-PARTY-NOTICES.txt](./THIRD-PARTY-NOTICES.txt)）

---

## 核心功能全景（6 大 Ribbon 分组 · 35 项专业能力）

| 分组 | 功能项 |
| :--- | :--- |
| **原生增强** | 纵轴归零、条形逆序、趋势误差（6 种趋势线 + 4 种误差线）、次轴同色 |
| **统计图表** | 帕累托图（排列图）、频数直方图（`COUNTIFS` 实时公式）、箱线图（`INC`/`EXC`）、控制图（I / I-MR / $3\sigma$） |
| **衍生图表** | 甘特图、哑铃图、旋风图、四象限、棒棒糖、坡度图、阶梯图（`hv`/`vh`）、子弹图、半圆仪表盘（3/5 段）、不等宽柱（Mekko）、华夫饼微图（`10×10`）、南丁格尔玫瑰图（`xlRadarFilled`）、小倍数面板图 |
| **规范校验** | 墨语工作台（黄金 6 项自检 + 脏检测无损刷新 + 整组安全删除 + 规则 4 直接标注 + 规则 6 快捷导出）、样式提纯、主题配色（3 套出版级色盲友好色板）、量级缩写（`K`/`M` 整组生效 + 中文「万」缩放辅助列复制新图）、撤销样式（跨表隔离 20 槽位回滚栈） |
| **动态交互** | 绑定超表（`ListObject` 双入口自动重绑）、动态名称（非易失 `INDEX+MATCH`，零 `OFFSET`）、控件联动（全宿主下拉列表双入口）、空值断点（非破坏性 `#N/A` 镜像防跌零） |
| **交付与关于** | 高清导出（150/300/600 DPI PNG 与无损矢量 EMF，支持图表组拼接/批量双模式与华夫饼微图导出）、智能图表选型向导、WinUI 3 设置中心、关于与脱敏诊断 |

---

## 安装与部署

1. **推荐：统一中文安装包**：下载并运行 `InkCraft-Setup-0.1.0.exe`（自动探测 Excel 位数与 WPS 个人版/专业版，支持 Win11 开始菜单卸载与覆盖升级）。
2. **绿色免安装 ZIP 包**：解压 `InkCraft-Portable-0.1.0.zip` 至固定目录，关闭 Excel / WPS 后双击 `register.cmd` 注册；移除时运行 `unregister.cmd`。

---

## 工程文档与验收报告

* [工程规格说明书（冻结基线 v0.1.0）](./docs/InkCraft%20·%20墨语开发规划与%20v0.1.0工程规格说明书.md)
* [Excel (2016–365) 与 WPS 表格图表及数据可视化知识库（v1.1 冻结基线）](./docs/Excel%20(2016–365)%20与%20WPS%20表格图表及数据可视化知识库%20v1.0.md)
* [M1 核心闭环验收报告](./docs/superpowers/poc-reports/m1-core-loop-report.md)
* [M2 图库与原生增强验收报告](./docs/superpowers/poc-reports/m2-library-and-native-report.md)
* [M3 与 v0.1.0 正式发布验收报告](./docs/superpowers/poc-reports/m3-v010-release-report.md)

---

## 本地开发与构建

```powershell
# 1. 构建 .NET Framework 4.8 与 32/64 位 Excel-DNA .xll 并运行 MSTest
dotnet build InkCraft.sln -c Release
dotnet test tests/InkCraft.Core.Tests/InkCraft.Core.Tests.csproj -c Release --no-build

# 2. 类型检查、打包 WPS 离线加载项并运行 Vitest
npm --prefix src/InkCraft.Wps ci
npm --prefix src/InkCraft.Wps run typecheck
npm --prefix src/InkCraft.Wps run build
npm --prefix src/InkCraft.Wps test

# 3. 打包 Inno Setup 安装包与绿色免安装 ZIP + SHA256SUMS.txt
& "C:\Program Files (x86)\Inno Setup 6\ISCC.exe" installer\InkCraft.iss
powershell.exe -NoProfile -ExecutionPolicy Bypass -File tools\build-portable-zip.ps1
```
