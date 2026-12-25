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
using InkCraft.Core.Copy;
using InkCraft.Core.Diagnostics;
using InkCraft.Core.Metadata;
using InkCraft.Core.Native;
using InkCraft.Core.Ribbon;
using InkCraft.Core.Wizard;
using InkCraft.Excel.Dialogs;
using InkCraft.Excel.Engine;
using InkCraft.Excel.Export;
using InkCraft.Excel.Native;
using InkCraft.Excel.Styling;
using InkCraft.Excel.TaskPane;

namespace InkCraft.Excel.Ribbon;

[ComVisible(true)]
public sealed class InkCraftRibbon : ExcelRibbon
{
    private const string AppVersion = "0.1.0-m2";
    private static readonly string[] ThemeCycleOrder = { "fluent_modern", "editorial_slate", "academic_okabe" };

    private static readonly Dictionary<string, string> ControlIconMap = new(StringComparer.OrdinalIgnoreCase)
    {
        ["ic_btn_zero_y"] = "zero_y.png",
        ["ic_btn_bar_reverse"] = "bar_reverse.png",
        ["ic_btn_trend_error"] = "trend_error.png",
        ["ic_btn_secondary_color"] = "secondary_color.png",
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
        ["ic_btn_slope"] = "slope.png",
        ["ic_btn_step"] = "step.png",
        ["ic_btn_bullet"] = "bullet.png",
        ["ic_btn_gauge"] = "gauge.png",
        ["ic_btn_mekko"] = "mekko.png",
        ["ic_btn_waffle"] = "waffle.png",
        ["ic_btn_rose"] = "rose.png",
        ["ic_btn_panel"] = "panel.png",
        ["ic_btn_poc_pane"] = "audit_pane.png",
        ["ic_btn_audit_pane"] = "audit_pane.png",
        ["ic_btn_denoise"] = "denoise.png",
        ["ic_btn_theme"] = "theme.png",
        ["ic_btn_unit_scale"] = "unit_scale.png",
        ["ic_btn_restore_style"] = "restore_style.png",
        ["ic_btn_export"] = "export.png",
        ["ic_btn_wizard"] = "wizard.png",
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
        ["ic_btn_lollipop"] = "lollipop",
        ["ic_btn_slope"] = "slope",
        ["ic_btn_step"] = "step",
        ["ic_btn_bullet"] = "bullet",
        ["ic_btn_gauge"] = "gauge",
        ["ic_btn_mekko"] = "mekko",
        ["ic_btn_waffle"] = "waffle",
        ["ic_btn_rose"] = "rose",
        ["ic_btn_panel"] = "panel"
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
        CreateChartByType(chartType);
    }

    private void CreateChartByType(string chartType)
    {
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

        var stepMode = "step-after";
        if (string.Equals(chartType, "step", StringComparison.OrdinalIgnoreCase))
        {
            var choice = MessageBox.Show(
                "选择阶梯跳变模式：\n• 点击「是」：先平后跳（step-after / hv，默认）\n• 点击「否」：先跳后平（step-before / vh）\n• 点击「取消」返回",
                "墨语 · 阶梯图",
                MessageBoxButtons.YesNoCancel,
                MessageBoxIcon.Question);
            if (choice == DialogResult.Cancel) return;
            stepMode = choice == DialogResult.No ? "step-before" : "step-after";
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
                IncludeMrChart = includeMr,
                StepMode = stepMode
            });
        }, suspendHostUi: true);

        ShowActionFeedback($"生成 {chartType}", result);
    }

    public void OnZeroYAxis(IRibbonControl control)
    {
        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
            }
            return ExcelNativeEnhancementService.ZeroYAxis((object)wb, (object)ws, (object)co, new Func<bool>(() =>
                MessageBox.Show(
                    "检测到当前图表数据全部为负值，是否将纵轴上限归零（MaximumScale = 0）？",
                    "墨语 · 纵轴归零",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question) == DialogResult.Yes));
        }, suspendHostUi: true);

        ShowActionFeedback("纵轴归零", result);
    }

    public void OnBarReverse(IRibbonControl control)
    {
        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的 2D 条形图。" };
            }
            return ExcelNativeEnhancementService.ReverseBarCategories(wb, ws, co);
        }, suspendHostUi: true);

        ShowActionFeedback("条形逆序", result);
    }

    public void OnTrendOrErrorBar(IRibbonControl control)
    {
        dynamic checkApp = ExcelDnaUtil.Application;
        if (!TryGetEmbeddedChart((object)checkApp, out _, out _, out dynamic checkCo))
        {
            MessageBox.Show("[IC-E005] 请先选中工作表中的嵌入式图表。", "墨语 · 趋势误差", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }
        var isStacked2D = false;
        try { isStacked2D = NativeEnhancementRules.Is2DStacked(Convert.ToInt32(checkCo.Chart.ChartType)); } catch { /* ignore */ }

        var dlg = new TrendErrorDialog(isStacked2D);
        if (dlg.ShowDialog() != true || dlg.ResultRequest == null) return;
        var req = dlg.ResultRequest;

        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
            }
            return ExcelNativeEnhancementService.ApplyTrendlineOrErrorBar(wb, ws, co, req);
        }, suspendHostUi: true);

        ShowActionFeedback("趋势误差", result);
    }

    public void OnSecondaryAxisColor(IRibbonControl control)
    {
        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中包含次坐标轴的嵌入式图表。" };
            }
            return ExcelNativeEnhancementService.SyncSecondaryAxisColor(wb, ws, co);
        }, suspendHostUi: true);

        ShowActionFeedback("次轴同色", result);
    }

    public void OnOpenWizard(IRibbonControl control)
    {
        try
        {
            var profile = CaptureSelectionProfile();
            var dlg = new ChartWizardDialog(profile);
            if (dlg.ShowDialog() == true && !string.IsNullOrWhiteSpace(dlg.SelectedChartKey))
            {
                if (string.Equals(dlg.SelectedAction, "insertSample", StringComparison.OrdinalIgnoreCase))
                {
                    InsertSampleTableForChart(dlg.SelectedChartKey!);
                }
                else
                {
                    CreateChartByType(dlg.SelectedChartKey!);
                }
            }
        }
        catch (Exception ex)
        {
            _logger.Error($"ChartWizardDialog error: {ex.Message}");
            MessageBox.Show($"打开选型向导失败：{ex.Message}", "墨语 · 选型向导", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
    }

    private static SelectionProfile CaptureSelectionProfile()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic sel = app.Selection;
            if (sel is null) return new SelectionProfile();
            var raw = sel.Value2;
            object?[,] grid;
            if (raw is object[,] arr) grid = arr;
            else if (raw != null) grid = new object?[,] { { raw } };
            else return new SelectionProfile();

            var rows = grid.GetLength(0);
            var cols = grid.GetLength(1);
            var rLo = grid.GetLowerBound(0);
            var cLo = grid.GetLowerBound(1);
            var startR = rows > 1 ? 1 : 0;
            var numCols = 0;
            for (var c = 0; c < cols; c++)
            {
                var hasNum = false;
                for (var r = startR; r < rows; r++)
                {
                    var v = grid[rLo + r, cLo + c];
                    if (v is double or int or long or decimal)
                    {
                        hasNum = true;
                        break;
                    }
                }
                if (hasNum) numCols++;
            }
            var addr = string.Empty;
            try { addr = Convert.ToString(sel.Address) ?? string.Empty; } catch { /* ignore */ }
            return new SelectionProfile
            {
                HasSelection = rows > 0 && cols > 0,
                TotalRows = rows,
                TotalCols = cols,
                NumericCols = numCols,
                Address = addr
            };
        }
        catch
        {
            return new SelectionProfile();
        }
    }

    private void InsertSampleTableForChart(string chartKey)
    {
        var term = TerminologyRegistry.GetChartTerm(chartKey);
        if (term == null || term.SampleTable.Count < 2) return;

        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic wb = app.ActiveWorkbook;
            if (wb is null)
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E001", Message = "请先打开工作簿。" };
            }
            dynamic ws = wb.Worksheets.Add();
            var rows = term.SampleTable.Count;
            var cols = term.SampleTable[0].Count;
            var matrix = new object[rows, cols];
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < cols && c < term.SampleTable[r].Count; c++)
                {
                    matrix[r, c] = term.SampleTable[r][c];
                }
            }
            dynamic rng = ws.Range[ws.Cells[1, 1], ws.Cells[rows, cols]];
            rng.Value2 = matrix;
            try { rng.Columns.AutoFit(); } catch { /* ignore */ }
            try { rng.Select(); } catch { /* ignore */ }
            return new EngineActionResult
            {
                Success = true,
                Message = $"已在新工作表插入「{term.CanonicalName}」标准示例数据并自动选中，现在可直接点击功能区对应图表按钮一键生成。"
            };
        }, suspendHostUi: true);

        ShowActionFeedback("插入示例数据", result);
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
                return new EngineActionResult { Success = false, ErrorCode = "IC-E006", Message = "区域微图（华夫饼图）不支持样式提纯。" };
            }
            ExcelStyleRollbackManager.CaptureBeforeMutation(wb, ws, co);
            foreach (var target in ResolveChartOrGroup((object)ws, (object)co, meta))
            {
                ExcelChartAudit.ApplyOneClickPolish(target, settings.DefaultThemeId, TryExtractMeta(target));
            }
            return new EngineActionResult { Success = true, Message = "已完成出版级样式提纯（已保护辅助系列并保存恢复快照）。" };
        }, suspendHostUi: true);

        ShowActionFeedback("样式提纯", result);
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
            "选择无损自定义量级缩写格式（绝不修改原单元格数值）：\n• 点击「是」应用千位 K（0.0,\"K\"）\n• 点击「否」应用百万位 M（0.0,,\"M\"）\n• 点击「取消」返回",
            "墨语 · 量级缩写",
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

        ShowActionFeedback("量级缩写", result);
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

        ShowActionFeedback("撤销样式", result);
    }

    public void OnExportImage(IRibbonControl control)
    {
        // Pre-validate chart selection BEFORE opening SaveFileDialog so user is never prompted for a path without a chart
        dynamic checkApp = ExcelDnaUtil.Application;
        if (!TryGetEmbeddedChart((object)checkApp, out _, out _, out _))
        {
            MessageBox.Show("[IC-E005] 请先选中工作表中的嵌入式图表。", "墨语 · 导出图片", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            return;
        }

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
        try
        {
            var dlg = new AboutDialog(AppVersion, BuildRedactedDiagnostics());
            dlg.ShowDialog();
        }
        catch (Exception ex)
        {
            _logger.Error($"AboutDialog error: {ex.Message}");
            MessageBox.Show($"墨语 · InkCraft v{AppVersion}\n{BuildRedactedDiagnostics()}", "关于墨语 · InkCraft", MessageBoxButtons.OK, MessageBoxIcon.Information);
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
