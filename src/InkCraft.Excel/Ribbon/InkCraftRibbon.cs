using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using InkCraft.Core.Config;
using InkCraft.Core.Copy;
using InkCraft.Core.Diagnostics;
using InkCraft.Core.Metadata;
using InkCraft.Core.Native;
using InkCraft.Core.Ribbon;
using InkCraft.Core.Schemas;
using InkCraft.Core.Wizard;
using InkCraft.Excel.Dialogs;
using InkCraft.Excel.Dynamic;
using InkCraft.Excel.Engine;
using InkCraft.Excel.Export;
using InkCraft.Excel.Native;
using InkCraft.Excel.Styling;
using InkCraft.Excel.TaskPane;
using InkCraft.Excel.UI;

namespace InkCraft.Excel.Ribbon;

[ComVisible(true)]
public sealed class InkCraftRibbon : ExcelRibbon
{
    private const string AppVersion = "0.1.0";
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
        ["ic_btn_bind_table"] = "bind_table.png",
        ["ic_btn_dyn_name"] = "dyn_name.png",
        ["ic_btn_ctrl_link"] = "ctrl_link.png",
        ["ic_btn_na_break"] = "na_break.png",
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

    private void ExecuteRibbonSafe(string title, Action action)
    {
        try
        {
            action();
        }
        catch (Exception ex)
        {
            _logger.Error($"{title} unhandled error: {ex.Message}");
            WinUiDialogService.ShowError($"墨语 · {title}", $"执行失败：{ex.Message}");
        }
    }

    public void OnToggleTaskPane(IRibbonControl control) =>
        ExecuteRibbonSafe("墨语工作台", () => PocTaskPaneHost.Toggle());

    public void OnCreateM1Chart(IRibbonControl control)
    {
        if (control == null || !ControlChartMap.TryGetValue(control.Id, out var chartType)) return;
        var label = TerminologyRegistry.GetChartTerm(chartType)?.CanonicalName ?? chartType;
        ExecuteRibbonSafe(label, () => CreateChartByType(chartType));
    }

    private static void ApplySettingsToRuntime(InkCraftSettings settings)
    {
        ExcelChartThemeStyler.ApplyRenderPreferences(
            settings.DefaultFontFamily,
            settings.AutoApplyPolishOnCreate,
            settings.ShowDataLabelsByDefault);
        ExcelStyleRollbackManager.ApplyCapacity(settings.StyleRollbackCapacity);
    }

    private void CreateChartByType(string chartType)
    {
        var settings = _settingsStore.Load();
        ApplySettingsToRuntime(settings);

        // Check if user currently selected an existing managed chart of the same chartType (re-edit flow §4.3)
        InkCraftMetadata? existingMeta = null;
        try
        {
            dynamic probeApp = ExcelDnaUtil.Application;
            if (TryGetEmbeddedChart((object)probeApp, out _, out _, out dynamic probeCo))
            {
                var m = TryExtractMeta((object)probeCo);
                if (m != null && string.Equals(m.ChartType, chartType, StringComparison.OrdinalIgnoreCase))
                    existingMeta = m;
            }
        }
        catch { /* ignore */ }

        var req = new CreateChartRequest
        {
            ChartType = chartType,
            ThemeId = settings.DefaultThemeId,
            CanvasPreset = settings.DefaultCanvasPreset,
            AuxMode = settings.DefaultAuxMode,
            IncludeHiddenRows = settings.IncludeHiddenRows,
            ConfirmPerformanceLimit = prompt => WinUiDialogService.ShowConfirm(
                "墨语 · 性能安全红线提醒",
                "选区规模超过推荐性能红线",
                prompt,
                primaryText: "仍要继续",
                secondaryText: "取消生成",
                isDestructive: false)
        };

        var dialogAction = ChartParamDialogAction.CreateNew;
        var schema = ChartSchemaCatalog.GetSchema(chartType);
        if (schema != null && (existingMeta != null || ChartSchemaCatalog.HasInteractiveParams(chartType)))
        {
            var dlg = new ChartParamDialog(schema, settings, existingMeta);
            if (dlg.ShowDialog() != true || dlg.Action == ChartParamDialogAction.Cancel) return;
            dialogAction = dlg.Action;
            dlg.ApplyToRequest(req);
        }

        if (dialogAction == ChartParamDialogAction.DeleteExisting)
        {
            var confirmDel = WinUiDialogService.ShowConfirm(
                "墨语 · 安全删除",
                "确认安全删除受控图表 / 整组？",
                "将同步删除受控图表对象及关联辅助区，绝不影响无关用户图表。",
                primaryText: "确认删除",
                secondaryText: "取消",
                isDestructive: true);
            if (!confirmDel) return;
            var delRes = AddInEntry.Guard.Execute<EngineActionResult>(() =>
            {
                dynamic app = ExcelDnaUtil.Application;
                if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
                    return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中嵌入式墨语图表。" };
                return (EngineActionResult)ExcelChartRefreshEngine.DeleteManagedObjectOrGroup(wb, ws, co);
            }, suspendHostUi: true);
            ShowActionFeedback("安全删除", delRes, settings.SuccessFeedbackMode);
            return;
        }

        if (dialogAction == ChartParamDialogAction.ReEditExisting)
        {
            var reRes = AddInEntry.Guard.Execute<EngineActionResult>(() =>
            {
                dynamic app = ExcelDnaUtil.Application;
                if (!TryGetEmbeddedChart((object)app, out dynamic wb, out _, out dynamic co))
                    return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中嵌入式墨语图表。" };
                return (EngineActionResult)ExcelChartRefreshEngine.RefreshChart(wb, co);
            }, suspendHostUi: true);
            ShowActionFeedback("无损刷新重绘", reRes, settings.SuccessFeedbackMode);
            return;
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
            var created = ExcelChartRefreshEngine.CreateFromSelection(wb, ws, sel, req);
            if (created.Success && settings.HideDedicatedAuxSheet && string.Equals(req.AuxMode, "dedicatedSheet", StringComparison.OrdinalIgnoreCase))
            {
                TryHideAuxSheet(wb);
            }
            return created;
        }, suspendHostUi: true);

        var termName = TerminologyRegistry.GetChartTerm(chartType)?.CanonicalName ?? chartType;
        ShowActionFeedback($"生成{termName}", result, settings.SuccessFeedbackMode);
        if (result.Success && result.Value?.Success == true && settings.AutoOpenTaskPaneOnCreate)
        {
            try { PocTaskPaneHost.EnsureVisible(); } catch { /* ignore */ }
        }
    }

    private static void TryHideAuxSheet(dynamic wb)
    {
        try
        {
            var count = Convert.ToInt32(wb.Worksheets.Count);
            for (var i = 1; i <= count; i++)
            {
                dynamic s = wb.Worksheets[i];
                if (string.Equals(Convert.ToString(s.Name), "_InkCraft_Data", StringComparison.OrdinalIgnoreCase))
                {
                    s.Visible = 0; // xlSheetHidden
                    break;
                }
            }
        }
        catch { /* ignore */ }
    }

    public void OnZeroYAxis(IRibbonControl control) => ExecuteRibbonSafe("纵轴归零", () =>
    {
        var settings = _settingsStore.Load();
        ApplySettingsToRuntime(settings);
        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
            }
            return ExcelNativeEnhancementService.ZeroYAxis((object)wb, (object)ws, (object)co, new Func<bool>(() =>
                WinUiDialogService.ShowConfirm(
                    "墨语 · 纵轴归零",
                    "检测到当前数据全部为负值",
                    "是否将纵轴上限归零（MaximumScale = 0）以符合负值图表基线规范？",
                    primaryText: "将上限归零",
                    secondaryText: "保持不变")));
        }, suspendHostUi: true);

        ShowActionFeedback("纵轴归零", result, settings.SuccessFeedbackMode);
    });

    public void OnBarReverse(IRibbonControl control) => ExecuteRibbonSafe("条形逆序", () =>
    {
        var settings = _settingsStore.Load();
        ApplySettingsToRuntime(settings);
        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的 2D 条形图。" };
            }
            return ExcelNativeEnhancementService.ReverseBarCategories(wb, ws, co);
        }, suspendHostUi: true);

        ShowActionFeedback("条形逆序", result, settings.SuccessFeedbackMode);
    });

    public void OnTrendOrErrorBar(IRibbonControl control) => ExecuteRibbonSafe("趋势误差", () =>
    {
        var settings = _settingsStore.Load();
        ApplySettingsToRuntime(settings);
        dynamic checkApp = ExcelDnaUtil.Application;
        if (!TryGetEmbeddedChart((object)checkApp, out _, out _, out dynamic checkCo))
        {
            WinUiDialogService.ShowWarning("墨语 · 趋势误差", "[IC-E005] 请先选中工作表中的嵌入式图表。");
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

        ShowActionFeedback("趋势误差", result, settings.SuccessFeedbackMode);
    });

    public void OnSecondaryAxisColor(IRibbonControl control) => ExecuteRibbonSafe("次轴同色", () =>
    {
        var settings = _settingsStore.Load();
        ApplySettingsToRuntime(settings);
        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中包含次坐标轴的嵌入式图表。" };
            }
            return ExcelNativeEnhancementService.SyncSecondaryAxisColor(wb, ws, co);
        }, suspendHostUi: true);

        ShowActionFeedback("次轴同色", result, settings.SuccessFeedbackMode);
    });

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
                    InsertSampleTableForChart(dlg.SelectedChartKey!, autoCreate: false);
                }
                else if (string.Equals(dlg.SelectedAction, "insertSampleAndCreate", StringComparison.OrdinalIgnoreCase))
                {
                    InsertSampleTableForChart(dlg.SelectedChartKey!, autoCreate: true);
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
            WinUiDialogService.ShowError("墨语 · 选型向导", $"打开选型向导失败：{ex.Message}");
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

    private void InsertSampleTableForChart(string chartKey, bool autoCreate)
    {
        var settings = _settingsStore.Load();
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

            if (autoCreate)
            {
                ApplySettingsToRuntime(settings);
                var created = ExcelChartRefreshEngine.CreateFromSelection(wb, ws, rng, new CreateChartRequest
                {
                    ChartType = chartKey,
                    ThemeId = settings.DefaultThemeId,
                    CanvasPreset = settings.DefaultCanvasPreset,
                    AuxMode = settings.DefaultAuxMode,
                    IncludeHiddenRows = settings.IncludeHiddenRows
                });
                if (created.Success && settings.HideDedicatedAuxSheet && string.Equals(settings.DefaultAuxMode, "dedicatedSheet", StringComparison.OrdinalIgnoreCase))
                {
                    TryHideAuxSheet(wb);
                }
                return created;
            }

            return new EngineActionResult
            {
                Success = true,
                Message = $"已在新工作表插入「{term.CanonicalName}」标准示例数据并自动选中，现在可直接点击功能区对应图表按钮一键生成。"
            };
        }, suspendHostUi: true);

        ShowActionFeedback(autoCreate ? $"生成{term.CanonicalName}" : "插入示例数据", result, settings.SuccessFeedbackMode);
        if (autoCreate && result.Success && result.Value?.Success == true && settings.AutoOpenTaskPaneOnCreate)
        {
            try { PocTaskPaneHost.EnsureVisible(); } catch { /* ignore */ }
        }
    }

    public void OnDenoise(IRibbonControl control) => ExecuteRibbonSafe("样式提纯", () =>
    {
        var settings = _settingsStore.Load();
        ApplySettingsToRuntime(settings);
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

        ShowActionFeedback("样式提纯", result, settings.SuccessFeedbackMode);
    });

    public void OnCycleTheme(IRibbonControl control) => ExecuteRibbonSafe("主题配色", () =>
    {
        var settings = _settingsStore.Load();
        ApplySettingsToRuntime(settings);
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
                return new EngineActionResult { Success = false, ErrorCode = "IC-E006", Message = "区域微图（华夫饼图）不支持主题配色。" };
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
                    target.ShapeRange.AlternativeText = MetadataEnvelope.AppendOrReplace(alt, meta);
                }
                else
                {
                    ExcelChartAudit.ApplyOneClickPolish(target, nextTheme);
                }
            }
            return new EngineActionResult { Success = true, Message = $"已切换主题「{nextTheme}」（辅助系列已保护，支持一键撤销样式）。" };
        }, suspendHostUi: true);

        ShowActionFeedback("主题配色", result, settings.SuccessFeedbackMode);
    });

    public void OnUnitScale(IRibbonControl control) => ExecuteRibbonSafe("量级缩写", () =>
    {
        var settings = _settingsStore.Load();
        ApplySettingsToRuntime(settings);
        var unitKey = WinUiDialogService.ShowChoiceCards(
            "墨语 · 量级缩写",
            "选择数字格式化减负方式",
            "K / M 仅修改显示格式且支持整组图表一键撤销；中文“万”严禁使用失真纯格式，将安全复制新图并生成 /10000 缩放辅助列。",
            new[]
            {
                new WinUiChoiceOption { Key = "K", Title = "千位缩写 K（0.0,\"K\"）", Description = "适合万元以下大额指标，如 125,000 显示为 125.0K（支持整组生效）。", Badge = "常用" },
                new WinUiChoiceOption { Key = "M", Title = "百万位缩写 M（0.0,,\"M\"）", Description = "适合营收、GMV 等百万级以上大额数据，如 3,450,000 显示为 3.5M。" },
                new WinUiChoiceOption { Key = "wan", Title = "中文「万」单位（复制新图 + /10000 缩放列）", Description = "在 _InkCraft_Data 建立 /10000 辅助列并复制新图（单位：万），原数据与原图零修改。", Badge = "中文报告" }
            });
        if (string.IsNullOrEmpty(unitKey)) return;

        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
            }
            if (string.Equals(unitKey, "wan", StringComparison.OrdinalIgnoreCase))
            {
                return ExcelUnitScaleService.CreateWanScaledChartCopy(wb, ws, co, settings.DefaultThemeId);
            }
            var meta = TryExtractMeta((object)co);
            var targets = ResolveChartOrGroup((object)ws, (object)co, meta);
            return ExcelUnitScaleService.ApplyUnitScaleToGroup(wb, ws, targets, unitKey!);
        }, suspendHostUi: true);

        ShowActionFeedback("量级缩写", result, settings.SuccessFeedbackMode);
    });

    public void OnRestoreStyle(IRibbonControl control) => ExecuteRibbonSafe("撤销样式", () =>
    {
        var settings = _settingsStore.Load();
        var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (!TryGetEmbeddedChart((object)app, out dynamic wb, out dynamic ws, out dynamic co))
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
            }
            return ExcelStyleRollbackManager.RestoreSelected(wb, ws, co);
        }, suspendHostUi: true);

        ShowActionFeedback("撤销样式", result, settings.SuccessFeedbackMode);
    });

    public void OnExportImage(IRibbonControl control) => ExecuteRibbonSafe("导出图片", () =>
    {
        dynamic checkApp = ExcelDnaUtil.Application;
        var hasChart = TryGetEmbeddedChart((object)checkApp, out dynamic checkWb, out dynamic checkWs, out dynamic checkCo);
        dynamic? waffleRange = null;
        string? waffleName = null;
        if (!hasChart)
        {
            (waffleRange, waffleName) = TryFindSelectedRangeVisual((object)checkApp);
            if (waffleRange is null)
            {
                WinUiDialogService.ShowWarning("墨语 · 导出图片", "[IC-E005] 请先选中工作表中的嵌入式图表，或选中受控华夫饼微图（_InkCraft_Range_*）。");
                return;
            }
        }

        var settings = _settingsStore.Load();
        var groupMode = GroupExportMode.StitchedSingleImage;
        if (hasChart)
        {
            var meta = TryExtractMeta((object)checkCo);
            if (meta != null && !string.IsNullOrWhiteSpace(meta.GroupId))
            {
                var members = ResolveChartOrGroup((object)checkWs, (object)checkCo, meta);
                if (members.Count > 1)
                {
                    var pickedMode = WinUiDialogService.ShowChoiceCards(
                        "墨语 · 图表组导出模式",
                        $"检测到受控图表组（共 {members.Count} 张子图）",
                        "请选择按原网格布局无缝拼接为单张图片，或按序号批量导出为多张独立图片。",
                        new[]
                        {
                            new WinUiChoiceOption { Key = "stitched", Title = "按原网格拼接为单张高清图（推荐）", Description = "保持全部子图相对位置与统一比例，无缝合成单张高清 PNG。", Badge = "推荐" },
                            new WinUiChoiceOption { Key = "batch", Title = "批量导出至文件夹（_01, _02...）", Description = "逐张输出独立高清 PNG 或无损矢量 EMF 文件，便于分别排版。" }
                        });
                    if (pickedMode == null) return;
                    groupMode = pickedMode == "batch" ? GroupExportMode.BatchToFolder : GroupExportMode.StitchedSingleImage;
                }
            }
        }

        var chartTypeTag = hasChart ? (TryExtractMeta((object)checkCo)?.ChartType ?? "Chart") : "waffle";
        var defaultExt = string.Equals(settings.DefaultExportFormat, "emf", StringComparison.OrdinalIgnoreCase) ? "emf" : "png";
        var suggestedFile = SettingsStore.FormatExportFileName(settings.ExportFileNameTemplate, chartTypeTag, defaultExt);

        using var dlg = new System.Windows.Forms.SaveFileDialog
        {
            Title = hasChart
                ? $"导出高清图表（当前默认 {settings.DefaultExportDpi} DPI）"
                : $"导出华夫饼区域微图（{waffleName} · {settings.DefaultExportDpi} DPI）",
            Filter = $"高清 PNG ({settings.DefaultExportDpi} DPI)|*.png|无损矢量 EMF|*.emf",
            FilterIndex = defaultExt == "emf" ? 2 : 1,
            FileName = suggestedFile
        };
        if (dlg.ShowDialog() != System.Windows.Forms.DialogResult.OK) return;

        var format = Path.GetExtension(dlg.FileName).Equals(".emf", StringComparison.OrdinalIgnoreCase)
            ? ExportImageFormat.Emf
            : ExportImageFormat.Png;

        var result = AddInEntry.Guard.Execute<ChartExportResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            if (hasChart)
            {
                if (!TryGetEmbeddedChart((object)app, out _, out dynamic ws, out dynamic co))
                {
                    return new ChartExportResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中工作表中的嵌入式图表。" };
                }
                return ExcelChartExportService.ExportSelectedChart(ws, co, new ChartExportOptions
                {
                    OutputPath = dlg.FileName,
                    Format = format,
                    Dpi = settings.DefaultExportDpi,
                    GroupMode = groupMode
                });
            }

            var (rng, _) = TryFindSelectedRangeVisual((object)app);
            return ExcelChartExportService.ExportRangeVisual(rng!, new ChartExportOptions
            {
                OutputPath = dlg.FileName,
                Format = format,
                Dpi = settings.DefaultExportDpi
            });
        }, suspendHostUi: false);

        if (!result.Success)
        {
            _logger.Error($"Export failed: [{result.ErrorCode}] {result.ErrorMessage}");
            WinUiDialogService.ShowError("墨语 · 导出图片", $"[{result.ErrorCode}] {result.ErrorMessage}");
            return;
        }

        var exp = result.Value!;
        if (exp.Success)
        {
            WinUiDialogService.ShowSuccess("墨语 · 导出图片", exp.Message, settings.SuccessFeedbackMode);
        }
        else
        {
            WinUiDialogService.ShowWarning("墨语 · 导出图片", $"[{exp.ErrorCode}] {exp.Message}");
        }
    });

    public void OnSettings(IRibbonControl control)
    {
        try
        {
            var dlg = new SettingsDialog(_settingsStore, BuildRedactedDiagnostics);
            if (dlg.ShowDialog() == true)
            {
                var updated = _settingsStore.Load();
                ApplySettingsToRuntime(updated);
                WinUiDialogService.ShowSuccess("墨语 · 插件设置", "偏好设置已保存并立即生效。", updated.SuccessFeedbackMode);
            }
        }
        catch (Exception ex)
        {
            _logger.Error($"SettingsDialog error: {ex.Message}");
            WinUiDialogService.ShowError("墨语 · 插件设置", $"打开设置中心失败：{ex.Message}");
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
            WinUiDialogService.ShowInfo("关于墨语 · InkCraft", $"墨语 · InkCraft v{AppVersion}\n{BuildRedactedDiagnostics()}");
        }
    }

    private void ShowActionFeedback(string title, InkCraft.Core.Host.GuardResult<EngineActionResult> guardRes, string feedbackMode = "toast")
    {
        if (!guardRes.Success)
        {
            _logger.Error($"{title} guard error: [{guardRes.ErrorCode}] {guardRes.ErrorMessage}");
            WinUiDialogService.ShowError($"墨语 · {title}", $"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}");
            return;
        }
        var act = guardRes.Value!;
        if (!act.Success)
        {
            _logger.Warn($"{title} rejected: [{act.ErrorCode}] {act.Message}");
            WinUiDialogService.ShowWarning($"墨语 · {title}", $"[{act.ErrorCode}] {act.Message}", act.Warnings);
            return;
        }
        WinUiDialogService.ShowSuccess($"墨语 · {title}", act.Message, feedbackMode, act.Warnings);
    }

    public void OnBindTable(IRibbonControl control) =>
        ExecuteRibbonSafe("绑定超表", () =>
        {
            var settings = _settingsStore.Load();
            var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic? wb = app.ActiveWorkbook;
                dynamic? ws = app.ActiveSheet;
                dynamic? sel = app.Selection;
                if (wb is null || ws is null)
                {
                    return new EngineActionResult { Success = false, ErrorCode = "IC-E001", Message = "请先打开工作簿并选中连续数据区域。" };
                }
                dynamic? co = TryGetEmbeddedChart((object)app, out dynamic _, out dynamic _, out dynamic foundCo) ? foundCo : null;
                return (EngineActionResult)ExcelDynamicInteractionService.BindTable(wb, ws, sel, co);
            }, suspendHostUi: true);
            ShowActionFeedback("绑定超表", result, settings.SuccessFeedbackMode);
        });

    public void OnDynamicName(IRibbonControl control) =>
        ExecuteRibbonSafe("动态名称", () =>
        {
            var settings = _settingsStore.Load();
            var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic? wb = app.ActiveWorkbook;
                dynamic? ws = app.ActiveSheet;
                dynamic? sel = app.Selection;
                if (wb is null || ws is null)
                {
                    return new EngineActionResult { Success = false, ErrorCode = "IC-E001", Message = "请先打开工作簿并选中包含表头的数据区域。" };
                }
                return ExcelDynamicInteractionService.CreateDynamicNames(wb, ws, sel);
            }, suspendHostUi: true);
            ShowActionFeedback("动态名称", result, settings.SuccessFeedbackMode);
        });

    public void OnControlLink(IRibbonControl control) =>
        ExecuteRibbonSafe("控件联动", () =>
        {
            var settings = _settingsStore.Load();
            ApplySettingsToRuntime(settings);
            var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic? wb = app.ActiveWorkbook;
                dynamic? ws = app.ActiveSheet;
                dynamic? sel = app.Selection;
                if (wb is null || ws is null)
                {
                    return new EngineActionResult { Success = false, ErrorCode = "IC-E001", Message = "请先打开工作簿并选中至少 3 列数据区域（分类 + 多个指标）。" };
                }
                dynamic? co = TryGetEmbeddedChart((object)app, out dynamic _, out dynamic _, out dynamic foundCo) ? foundCo : null;
                return (EngineActionResult)ExcelDynamicInteractionService.CreateControlLinkedChart(
                    wb,
                    ws,
                    sel,
                    settings.DefaultThemeId,
                    settings.DefaultCanvasPreset,
                    "sameSheetRight",
                    co);
            }, suspendHostUi: true);
            ShowActionFeedback("控件联动", result, settings.SuccessFeedbackMode);
        });

    public void OnNaBreak(IRibbonControl control) =>
        ExecuteRibbonSafe("空值断点", () =>
        {
            var settings = _settingsStore.Load();
            var picked = WinUiDialogService.ShowChoiceCards(
                "墨语 · 空值断点",
                "选择原表错误值处理策略",
                "将在右侧留白区生成非破坏性 #N/A 镜像列（零修改原数据与公式），防止二维折线图/散点图遇空单元格骤降为零。",
                new[]
                {
                    new WinUiChoiceOption { Key = "preserve", Title = "保留原有公式错误值（推荐）", Description = "仅将空白单元格与空字符串转为 NA()，原表 #DIV/0! 等错误保持可见以便排查。", Badge = "推荐" },
                    new WinUiChoiceOption { Key = "convert", Title = "空值与错误值一并转为 #N/A", Description = "将空白单元格及公式错误值统一屏蔽为 NA()，保证折线图无异常突刺。" }
                });
            if (picked == null) return;
            var convertErrors = string.Equals(picked, "convert", StringComparison.OrdinalIgnoreCase);
            var rebindChart = false;
            try
            {
                dynamic probeApp = ExcelDnaUtil.Application;
                if (TryGetEmbeddedChart((object)probeApp, out _, out _, out dynamic _))
                {
                    rebindChart = WinUiDialogService.ShowConfirm(
                        "墨语 · 空值断点",
                        "是否同步将当前图表切换至镜像数据源？",
                        "确认后将把当前二维折线/散点图的数据源重定向至非破坏性 #N/A 镜像列（原表数据与公式仍零修改）；取消则仅生成镜像列不改动原图。",
                        primaryText: "同步切换图表数据源",
                        secondaryText: "仅生成镜像列");
                }
            }
            catch { /* ignore */ }

            var result = AddInEntry.Guard.Execute<EngineActionResult>(() =>
            {
                dynamic app = ExcelDnaUtil.Application;
                dynamic? wb = app.ActiveWorkbook;
                dynamic? ws = app.ActiveSheet;
                dynamic? sel = app.Selection;
                if (wb is null || ws is null)
                {
                    return new EngineActionResult { Success = false, ErrorCode = "IC-E001", Message = "请先打开工作簿并选中数据列或二维折线/散点图。" };
                }
                dynamic? co = TryGetEmbeddedChart((object)app, out dynamic _, out dynamic _, out dynamic foundCo) ? foundCo : null;
                var major = 16;
                var build = 0;
                try
                {
                    string ver = Convert.ToString(app.Version) ?? "16.0";
                    var dot = ver.IndexOf('.');
                    if (int.TryParse(dot > 0 ? ver.Substring(0, dot) : ver, out int parsedMajor)) major = parsedMajor;
                    build = Convert.ToInt32(app.Build);
                }
                catch { /* ignore */ }
                return (EngineActionResult)ExcelDynamicInteractionService.ApplyNaBreakMirror(wb, ws, sel, co, convertErrors, major, build, rebindChart);
            }, suspendHostUi: true);
            ShowActionFeedback("空值断点", result, settings.SuccessFeedbackMode);
        });

    private static (dynamic? RangeObj, string? Name) TryFindSelectedRangeVisual(object appObj)
    {
        try
        {
            dynamic app = appObj;
            dynamic? wb = app.ActiveWorkbook;
            dynamic? ws = app.ActiveSheet;
            dynamic? sel = app.Selection;
            if (wb is null) return (null, null);
            var count = Convert.ToInt32(wb.Names.Count);
            dynamic? firstMatch = null;
            string? firstName = null;
            for (var i = 1; i <= count; i++)
            {
                dynamic nm = wb.Names.Item(i);
                string n = Convert.ToString(nm.Name) ?? string.Empty;
                if (!n.StartsWith("_InkCraft_Range_", StringComparison.OrdinalIgnoreCase)) continue;
                try
                {
                    dynamic rng = nm.RefersToRange;
                    if (firstMatch is null) { firstMatch = rng; firstName = n; }
                    if (ws is not null && sel is not null &&
                        string.Equals(Convert.ToString(rng.Worksheet.Name), Convert.ToString(ws.Name), StringComparison.OrdinalIgnoreCase))
                    {
                        dynamic? inter = app.Intersect(sel, rng);
                        if (inter is not null) return (rng, n);
                    }
                }
                catch { /* ignore broken name */ }
            }
            return (firstMatch, firstName);
        }
        catch { return (null, null); }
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
            $"Settings: aux={s.DefaultAuxMode}, theme={s.DefaultThemeId}, font={s.DefaultFontFamily}, dpi={s.DefaultExportDpi}, feedback={s.SuccessFeedbackMode}, log={s.LogLevel}\n" +
            $"LastLog: {_logger.ReadLastErrorRedacted()}\n" +
            $"Process: {Process.GetCurrentProcess().ProcessName}";

        return PathRedactor.Redact(raw);
    }
}
