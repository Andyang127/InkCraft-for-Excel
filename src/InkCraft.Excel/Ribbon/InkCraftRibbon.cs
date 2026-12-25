using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using InkCraft.Core.Config;
using InkCraft.Core.Diagnostics;
using InkCraft.Core.Metadata;
using InkCraft.Core.Ribbon;
using InkCraft.Excel.Dialogs;
using InkCraft.Excel.Engine;
using InkCraft.Excel.Export;
using InkCraft.Excel.Styling;
using InkCraft.Excel.TaskPane;

namespace InkCraft.Excel.Ribbon;

[ComVisible(true)]
public sealed class InkCraftRibbon : ExcelRibbon
{
    private const string AppVersion = "0.1.0-m1";
    private static readonly string[] ThemeCycleOrder = { "ink_blue_orange", "academic_okabe", "business_slate" };

    private static readonly Dictionary<string, string> ControlIconMap = new(StringComparer.OrdinalIgnoreCase)
    {
        ["ic_btn_pareto"] = "pareto.png",
        ["ic_btn_spc"] = "spc.png",
        ["ic_btn_histogram"] = "histogram.png",
        ["ic_btn_boxplot"] = "boxplot.png",
        ["ic_btn_gantt"] = "gantt.png",
        ["ic_btn_dumbbell"] = "dumbbell.png",
        ["ic_btn_tornado"] = "tornado.png",
        ["ic_menu_more_derived"] = "more_derived.png",
        ["ic_btn_quadrant"] = "quadrant.png",
        ["ic_btn_lollipop"] = "lollipop.png",
        ["ic_btn_poc_pane"] = "audit_pane.png",
        ["ic_btn_audit_pane"] = "audit_pane.png",
        ["ic_btn_denoise"] = "denoise.png",
        ["ic_btn_theme"] = "theme.png",
        ["ic_btn_unit_scale"] = "unit_scale.png",
        ["ic_btn_restore_style"] = "restore_style.png",
        ["ic_btn_export"] = "export.png",
        ["ic_btn_settings"] = "settings.png",
        ["ic_btn_about"] = "about.png"
    };

    private static readonly Dictionary<string, string> ControlChartMap = new(StringComparer.OrdinalIgnoreCase)
    {
        ["ic_btn_pareto"] = "pareto",
        ["ic_btn_spc"] = "spc",
        ["ic_btn_histogram"] = "histogram",
        ["ic_btn_boxplot"] = "boxplot",
        ["ic_btn_gantt"] = "gantt",
        ["ic_btn_dumbbell"] = "dumbbell",
        ["ic_btn_tornado"] = "tornado",
        ["ic_btn_quadrant"] = "quadrant",
        ["ic_btn_lollipop"] = "lollipop"
    };

    private IRibbonUI? _ribbonUi;
    private readonly RibbonVisibilityEvaluator? _visibilityEvaluator;
    private readonly SettingsStore _settingsStore = new();
    private readonly RollingFileLogger _logger = new();
    private int _themeCycleIndex;

    public InkCraftRibbon()
    {
        _visibilityEvaluator = LoadVisibilityEvaluator();
    }

    public override string GetCustomUI(string ribbonId)
    {
        var asm = Assembly.GetExecutingAssembly();
        using var stream = asm.GetManifestResourceStream("InkCraft.Excel.Ribbon.Ribbon.xml");
        if (stream == null) throw new InvalidOperationException("Embedded Ribbon.xml resource not found.");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    public void OnRibbonLoad(IRibbonUI ribbonUi) => _ribbonUi = ribbonUi;

    public bool GetVisible(IRibbonControl control)
    {
        if (control == null || string.IsNullOrEmpty(control.Id)) return true;
        return _visibilityEvaluator?.IsVisible(control.Id) ?? true;
    }

    public Bitmap? GetButtonImage(IRibbonControl control)
    {
        if (control == null || string.IsNullOrEmpty(control.Id)) return null;
        if (!ControlIconMap.TryGetValue(control.Id, out var fileName)) return null;
        try
        {
            var asm = Assembly.GetExecutingAssembly();
            using var stream = asm.GetManifestResourceStream($"InkCraft.Excel.Icons.{fileName}");
            if (stream == null) return null;
            using var tmp = new Bitmap(stream);
            return new Bitmap(tmp);
        }
        catch
        {
            return null;
        }
    }

    public void OnToggleTaskPane(IRibbonControl control) => PocTaskPaneHost.Toggle();

    public void OnCreateM1Chart(IRibbonControl control)
    {
        if (control == null || !ControlChartMap.TryGetValue(control.Id, out var chartType)) return;
        var settings = _settingsStore.Load();

        var includeMr = false;
        if (string.Equals(chartType, "spc", StringComparison.OrdinalIgnoreCase))
        {
            includeMr = MessageBox.Show(
                "默认生成 I 图（单值控制图）。是否同时附加 MR 移动极差副图组成控制图组？",
                "墨语 · 控制图 (SPC)",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question) == DialogResult.Yes;
        }

        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic wb = app.ActiveWorkbook;
            dynamic ws = app.ActiveSheet;
            dynamic sel = app.Selection;
            if (wb is null || ws is null || sel is null)
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E001", Message = "请先打开工作簿并选中有效数据区域。" };
            }
            return ExcelChartRefreshEngine.CreateFromSelection(wb, ws, sel, new CreateChartRequest
            {
                ChartType = chartType,
                ThemeId = settings.DefaultThemeId,
                CanvasPreset = settings.DefaultCanvasPreset,
                AuxMode = settings.DefaultAuxMode,
                IncludeMrChart = includeMr
            });
        }, suspendHostUi: true);

        ShowActionFeedback($"生成 {chartType}", result);
    }

    public void OnDenoise(IRibbonControl control)
    {
        var settings = _settingsStore.Load();
        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
            }
            var meta = TryExtractMeta((object)co);
            if (meta != null && string.Equals(meta.ObjectModel, "RangeVisual", StringComparison.OrdinalIgnoreCase))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E006", Message = "区域微图（华夫饼）不支持一键去噪。" };
            }
            ExcelStyleRollbackManager.CaptureBeforeMutation(wb, ws, co);
            foreach (var target in ResolveChartOrGroup((object)ws, (object)co, meta))
            {
                ExcelChartAudit.ApplyOneClickPolish(target, settings.DefaultThemeId, TryExtractMeta(target));
            }
            return new EngineActionResult { Success = true, Message = "已完成出版级一键去噪与规范精修（已保护辅助系列并保存恢复快照）。" };
        }, suspendHostUi: true);

        ShowActionFeedback("一键去噪", result);
    }

    public void OnCycleTheme(IRibbonControl control)
    {
        _themeCycleIndex = (_themeCycleIndex + 1) % ThemeCycleOrder.Length;
        var nextTheme = ThemeCycleOrder[_themeCycleIndex];

        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
            }
            var rootMeta = TryExtractMeta((object)co);
            if (rootMeta != null && string.Equals(rootMeta.ObjectModel, "RangeVisual", StringComparison.OrdinalIgnoreCase))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E006", Message = "区域微图（华夫饼）不支持主题配色。" };
            }
            ExcelStyleRollbackManager.CaptureBeforeMutation(wb, ws, co);
            foreach (var targetObj in ResolveChartOrGroup((object)ws, (object)co, rootMeta))
            {
                dynamic target = targetObj;
                string alt = string.Empty;
                try { alt = Convert.ToString(target.ShapeRange.AlternativeText) ?? string.Empty; } catch { /* ignore */ }
                var meta = MetadataEnvelope.TryExtract(alt);
                if (meta != null)
                {
                    ExcelChartThemeStyler.RestyleChart(target, meta, nextTheme);
                    meta.ThemeId = nextTheme;
                    // Important #3: preserve user-authored AlternativeText prefix!
                    target.ShapeRange.AlternativeText = MetadataEnvelope.AppendOrReplace(alt, meta);
                }
                else
                {
                    ExcelChartAudit.ApplyOneClickPolish(target, nextTheme);
                }
            }
            return new EngineActionResult { Success = true, Message = $"已切换主题「{nextTheme}」（辅助系列已保护，支持一键恢复样式）。" };
        }, suspendHostUi: true);

        ShowActionFeedback("主题配色", result);
    }

    public void OnUnitScale(IRibbonControl control)
    {
        var choice = MessageBox.Show(
            "选择无损自定义单位格式（绝不修改原单元格数值）：\n• 点击「是」应用千位 K（0.0,\"K\"）\n• 点击「否」应用百万位 M（0.0,,\"M\"）\n• 点击「取消」返回",
            "墨语 · 单位减负",
            MessageBoxButtons.YesNoCancel,
            MessageBoxIcon.Question);
        if (choice == DialogResult.Cancel) return;
        var unitKey = choice == DialogResult.Yes ? "K" : "M";

        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
            }
            return ExcelUnitScaleService.ApplyUnitScale(wb, ws, co, unitKey);
        }, suspendHostUi: true);

        ShowActionFeedback("单位减负", result);
    }

    public void OnRestoreStyle(IRibbonControl control)
    {
        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
            }
            return ExcelStyleRollbackManager.RestoreSelected(wb, ws, co);
        }, suspendHostUi: true);

        ShowActionFeedback("恢复样式", result);
    }

    public void OnExportImage(IRibbonControl control)
    {
        var settings = _settingsStore.Load();
        using var dlg = new SaveFileDialog
        {
            Title = $"导出高清图表（当前默认 {settings.DefaultExportDpi} DPI）",
            Filter = $"高清 PNG ({settings.DefaultExportDpi} DPI)|*.png|无损矢量 EMF|*.emf",
            FileName = $"InkCraft_Chart_{DateTime.Now:yyyyMMdd_HHmmss}.png"
        };
        if (dlg.ShowDialog() != DialogResult.OK) return;

        var format = Path.GetExtension(dlg.FileName).Equals(".emf", StringComparison.OrdinalIgnoreCase)
            ? ExportImageFormat.Emf
            : ExportImageFormat.Png;

        var result = AddInEntry.Guard.Execute<ChartExportResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out _, out dynamic ws, out dynamic co))
            {
                return new ChartExportResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
            }
            return ExcelChartExportService.ExportSelectedChart(ws, co, new ChartExportOptions
            {
                OutputPath = dlg.FileName,
                Format = format,
                Dpi = settings.DefaultExportDpi
            });
        }, suspendHostUi: false);

        if (!result.Success)
        {
            _logger.Error($"Export failed: [{result.ErrorCode}] {result.ErrorMessage}");
            MessageBox.Show($"[{result.ErrorCode}] {result.ErrorMessage}", "墨语 · 导出图片", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

        var exp = result.Value!;
        MessageBox.Show(
            exp.Success ? exp.Message : $"[{exp.ErrorCode}] {exp.Message}",
            "墨语 · 导出图片",
            MessageBoxButtons.OK,
            exp.Success ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
    }

    public void OnSettings(IRibbonControl control)
    {
        try
        {
            var dlg = new SettingsDialog(_settingsStore, BuildRedactedDiagnostics);
            dlg.ShowDialog();
        }
        catch (Exception ex)
        {
            _logger.Error($"SettingsDialog error: {ex.Message}");
            MessageBox.Show($"打开设置窗口失败：{ex.Message}", "墨语 · 插件设置", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    public void OnAbout(IRibbonControl control)
    {
        var diag = BuildRedactedDiagnostics();
        var msg =
            $"墨语 · InkCraft  v{AppVersion}\n" +
            "Excel / WPS 专业图表增强插件\n" +
            "核心功能：统计与高阶衍生图表、出版级美化、零遮挡排版、高清矢量导出\n" +
            "隐私承诺：纯本地离线运行 · 零联网请求 · 零数据上传\n" +
            "By：【浅醉·墨语】Andy_127\n" +
            "Email：ypj127@163.com\n" +
            "GitHub：https://github.com/Andyang127/\n" +
            "Copyright © 2026 andy127\n\n" +
            "--- 环境诊断（已脱敏，点击「是」复制到剪贴板）---\n" + diag;

        if (MessageBox.Show(msg, "关于墨语 · InkCraft", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
        {
            try { Clipboard.SetText(diag); } catch { /* clipboard may be locked */ }
        }
    }

    private void ShowActionFeedback(string title, InkCraft.Core.Host.GuardResult<EngineActionResult> guardRes)
    {
        if (!guardRes.Success)
        {
            _logger.Error($"{title} guard error: [{guardRes.ErrorCode}] {guardRes.ErrorMessage}");
            MessageBox.Show($"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", $"墨语 · {title}", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var act = guardRes.Value!;
        if (!act.Success)
        {
            _logger.Warn($"{title} rejected: [{act.ErrorCode}] {act.Message}");
        }
        var body = act.Success ? act.Message : $"[{act.ErrorCode}] {act.Message}";
        if (act.Warnings.Count > 0) body += "\n\n警告：\n- " + string.Join("\n- ", act.Warnings);
        MessageBox.Show(body, $"墨语 · {title}", MessageBoxButtons.OK, act.Success ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
    }

    private static InkCraftMetadata? TryExtractMeta(object chartObj)
    {
        try
        {
            dynamic co = chartObj;
            string alt = Convert.ToString(co.ShapeRange.AlternativeText) ?? string.Empty;
            return MetadataEnvelope.TryExtract(alt);
        }
        catch { return null; }
    }

    private static List<object> ResolveChartOrGroup(object sheetObj, object chartObj, InkCraftMetadata? meta)
    {
        if (meta != null && !string.IsNullOrWhiteSpace(meta.GroupId))
        {
            var members = new List<object>();
            try
            {
                dynamic ws = sheetObj;
                var count = Convert.ToInt32(ws.ChartObjects().Count);
                for (var i = 1; i <= count; i++)
                {
                    object item = ws.ChartObjects(i);
                    var m = TryExtractMeta(item);
                    if (m != null && string.Equals(m.GroupId, meta.GroupId, StringComparison.OrdinalIgnoreCase))
                    {
                        members.Add(item);
                    }
                }
            }
            catch { /* ignore */ }
            if (members.Count > 0) return members;
        }
        return new List<object> { chartObj };
    }

    private static bool TryGetEmbeddedChart(object appObj, out dynamic wb, out dynamic ws, out dynamic co)
    {
        dynamic app = appObj;
        wb = null!;
        ws = null!;
        co = null!;
        try
        {
            wb = app.ActiveWorkbook;
            ws = app.ActiveSheet;
            dynamic activeChart = app.ActiveChart;
            if (wb is null || ws is null || activeChart is null) return false;
            dynamic parent = activeChart.Parent;
            if (parent is null) return false;
            _ = parent.ShapeRange;
            co = parent;
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static RibbonVisibilityEvaluator? LoadVisibilityEvaluator()
    {
        try
        {
            var asm = Assembly.GetExecutingAssembly();
            using var stream = asm.GetManifestResourceStream("InkCraft.Excel.Resources.ribbon-config.json");
            if (stream == null) return null;
            using var reader = new StreamReader(stream);
            return RibbonVisibilityEvaluator.FromJson(reader.ReadToEnd());
        }
        catch { return null; }
    }

    internal string BuildRedactedDiagnostics()
    {
        string excelVersion = "unknown";
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            excelVersion = $"{app.Version} (Build {app.Build})";
        }
        catch { /* ignore */ }

        var s = _settingsStore.Load();
        var raw =
            $"Plugin: InkCraft v{AppVersion}\n" +
            $"OS: {Environment.OSVersion}\n" +
            $"Host: Microsoft Excel {excelVersion} ({(Environment.Is64BitProcess ? "x64" : "x86")})\n" +
            $"XllPath: {ExcelDnaUtil.XllPath}\n" +
            $"Settings: aux={s.DefaultAuxMode}, theme={s.DefaultThemeId}, dpi={s.DefaultExportDpi}, log={s.LogLevel}\n" +
            $"LastLog: {_logger.ReadLastErrorRedacted()}\n" +
            $"Process: {Process.GetCurrentProcess().ProcessName}";

        return PathRedactor.Redact(raw);
    }
}
