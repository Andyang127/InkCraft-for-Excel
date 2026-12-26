using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using ExcelDna.Integration;
using InkCraft.Core.Config;
using InkCraft.Core.Metadata;
using InkCraft.Core.Styling;
using InkCraft.Excel.Engine;
using InkCraft.Excel.Export;
using InkCraft.Excel.Styling;
using InkCraft.Excel.UI;

namespace InkCraft.Excel.TaskPane;

public sealed class ExcelPaneSnapshot
{
    public string Mode { get; set; } = "empty"; // empty | range | inkcraft_chart | native_chart
    public string Title { get; set; } = string.Empty;
    public string Summary { get; set; } = string.Empty;
    public string Signature { get; set; } = string.Empty;
    public InkCraftMetadata? Metadata { get; set; }
    public string AuditText { get; set; } = string.Empty;
    public List<string> RangeVisualNames { get; set; } = new();
}

public partial class PocTaskPaneControl : UserControl
{
    private readonly SettingsStore _settingsStore = new();

    public PocTaskPaneControl()
    {
        InitializeComponent();
        Loaded += (_, _) =>
        {
            UpdateDpiInfo();
            SyncDefaultsFromSettings();
        };
    }

    private InkCraftSettings ApplySettingsToRuntime()
    {
        var s = _settingsStore.Load();
        ExcelChartThemeStyler.ApplyRenderPreferences(s.DefaultFontFamily, s.AutoApplyPolishOnCreate, s.ShowDataLabelsByDefault);
        ExcelStyleRollbackManager.ApplyCapacity(s.StyleRollbackCapacity);
        return s;
    }

    private void SyncDefaultsFromSettings()
    {
        try
        {
            var s = _settingsStore.Load();
            SelectComboByTag(CreateThemeCombo, ThemeRegistry.NormalizeThemeId(s.DefaultThemeId));
            SelectComboByTag(NativeThemeCombo, ThemeRegistry.NormalizeThemeId(s.DefaultThemeId));
            SelectComboByTag(CreatePresetCombo, s.DefaultCanvasPreset);
            SelectComboByTag(CreateAuxModeCombo, s.DefaultAuxMode);
        }
        catch { /* ignore */ }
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
                    s.Visible = 0;
                    break;
                }
            }
        }
        catch { /* ignore */ }
    }

    public void ApplySnapshot(ExcelPaneSnapshot snap, long elapsedMs)
    {
        if (!Dispatcher.CheckAccess())
        {
            Dispatcher.BeginInvoke(new Action(() => ApplySnapshot(snap, elapsedMs)));
            return;
        }

        ModeTitleText.Text = snap.Title;
        StatusText.Text = snap.Summary;
        LatencyText.Text = $"同步耗时：{elapsedMs} ms";
        UpdateDpiInfo();

        RangePanel.Visibility = snap.Mode == "range" ? Visibility.Visible : Visibility.Collapsed;
        InkCraftChartPanel.Visibility = snap.Mode == "inkcraft_chart" ? Visibility.Visible : Visibility.Collapsed;
        NativeChartPanel.Visibility = snap.Mode == "native_chart" ? Visibility.Visible : Visibility.Collapsed;

        if (snap.Mode == "inkcraft_chart" && snap.Metadata != null)
        {
            SelectComboByTag(EditThemeCombo, ThemeRegistry.NormalizeThemeId(snap.Metadata.ThemeId));
            SelectComboByTag(EditPresetCombo, snap.Metadata.CanvasPreset);
            DeleteManagedButton.Content = !string.IsNullOrWhiteSpace(snap.Metadata.GroupId)
                ? "安全删除整组图表（含辅助区）"
                : "安全删除当前受控图表";
            DirtyBannerText.Text = "源数据状态待检（点击检测或直接无损刷新）";
            DirtyBanner.Background = new SolidColorBrush(Color.FromRgb(0xE7, 0xF6, 0xEF));
            DirtyBanner.BorderBrush = new SolidColorBrush(Color.FromRgb(0xC4, 0xE8, 0xD8));
            DirtyBannerText.Foreground = new SolidColorBrush(Color.FromRgb(0x1E, 0x7E, 0x57));
        }
        else if (snap.Mode == "native_chart")
        {
            AuditSummaryText.Text = snap.AuditText;
        }

        if (snap.RangeVisualNames.Count > 0)
        {
            RangeVisualPanel.Visibility = Visibility.Visible;
            var prev = RangeVisualCombo.SelectedItem as string;
            RangeVisualCombo.ItemsSource = snap.RangeVisualNames;
            RangeVisualCombo.SelectedItem = prev != null && snap.RangeVisualNames.Contains(prev)
                ? prev
                : snap.RangeVisualNames[0];
        }
        else
        {
            RangeVisualPanel.Visibility = Visibility.Collapsed;
            RangeVisualCombo.ItemsSource = null;
        }
    }

    private void UpdateDpiInfo()
    {
        var dpi = VisualTreeHelper.GetDpi(this);
        DpiText.Text = $"DPI 缩放：{Math.Round(dpi.DpiScaleX * 100)}% ({dpi.PixelsPerInchX:0} DPI)";
    }

    private static string GetSelectedTag(ComboBox combo, string fallback) =>
        (combo.SelectedItem as ComboBoxItem)?.Tag as string ?? fallback;

    private static void SelectComboByTag(ComboBox combo, string? tag)
    {
        if (string.IsNullOrWhiteSpace(tag)) return;
        foreach (ComboBoxItem item in combo.Items)
        {
            if (string.Equals(item.Tag as string, tag, StringComparison.OrdinalIgnoreCase))
            {
                combo.SelectedItem = item;
                return;
            }
        }
    }

    private void ShowMessage(string text, bool isError)
    {
        GuardResultText.Foreground = isError
            ? (Brush)FindResource("WinUiErrorTextBrush")
            : (Brush)FindResource("WinUiAccentPressedBrush");
        GuardResultText.Text = text;
    }

    private void OnRefreshClick(object sender, RoutedEventArgs e)
    {
        var sw = Stopwatch.StartNew();
        var result = AddInEntry.Guard.Execute(() => PocTaskPaneHost.CaptureCurrentSnapshot());
        sw.Stop();

        if (!result.Success || result.Value == null)
        {
            ShowMessage($"[{result.ErrorCode}] {result.ErrorMessage}", isError: true);
            LatencyText.Text = $"同步耗时：{sw.ElapsedMilliseconds} ms";
            return;
        }

        ApplySnapshot(result.Value, sw.ElapsedMilliseconds);
        ShowMessage("当前选区状态已同步。", isError: false);
    }

    private static dynamic? TryGetEmbeddedChartObject(dynamic app)
    {
        dynamic? ch = null;
        try { ch = app.ActiveChart; } catch { return null; }
        if (ch is null) return null;
        try
        {
            dynamic parent = ch.Parent;
            _ = parent.ShapeRange; // fails cleanly on standalone ChartSheet
            return parent;
        }
        catch
        {
            return null;
        }
    }

    private void OnCreateFromSelectionClick(object sender, RoutedEventArgs e)
    {
        var settings = ApplySettingsToRuntime();
        var auxMode = GetSelectedTag(CreateAuxModeCombo, settings.DefaultAuxMode);
        var req = new CreateChartRequest
        {
            ChartType = GetSelectedTag(ChartTypeCombo, "bar_reverse"),
            ThemeId = GetSelectedTag(CreateThemeCombo, settings.DefaultThemeId),
            CanvasPreset = GetSelectedTag(CreatePresetCombo, settings.DefaultCanvasPreset),
            AuxMode = auxMode,
            IncludeHiddenRows = settings.IncludeHiddenRows,
            ConfirmPerformanceLimit = prompt => WinUiDialogService.ShowConfirm(
                "墨语 · 性能安全红线提醒",
                "选区规模超过推荐性能红线",
                prompt,
                primaryText: "仍要继续",
                secondaryText: "取消生成")
        };

        var guardRes = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            dynamic? ws = app.ActiveSheet;
            dynamic? sel = app.Selection;
            if (wb is null || ws is null || sel is null)
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E001", Message = "请先打开工作簿并选中数据区域。" };
            }
            var created = (EngineActionResult)ExcelChartRefreshEngine.CreateFromSelection(wb, ws, sel, req);
            if (created.Success && settings.HideDedicatedAuxSheet && string.Equals(auxMode, "dedicatedSheet", StringComparison.OrdinalIgnoreCase))
            {
                TryHideAuxSheet(wb);
            }
            return created;
        }, suspendHostUi: true);

        if (!guardRes.Success || guardRes.Value == null)
        {
            ShowMessage($"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: true);
            return;
        }

        var action = guardRes.Value;
        ShowMessage(action.Success ? action.Message : $"[{action.ErrorCode}] {action.Message}", isError: !action.Success);
        PocTaskPaneHost.RefreshPassive(force: true);
    }

    private void OnCheckDirtyClick(object sender, RoutedEventArgs e)
    {
        var guardRes = AddInEntry.Guard.Execute<DirtyCheckResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            dynamic? co = TryGetEmbeddedChartObject(app);
            if (wb is null || co is null)
            {
                return new DirtyCheckResult { IsInkCraftChart = false, IsDirty = false, Summary = "请先选中工作表中的嵌入式墨语图表。" };
            }
            return (DirtyCheckResult)ExcelChartRefreshEngine.CheckDirty(wb, co);
        });

        if (!guardRes.Success || guardRes.Value == null)
        {
            ShowMessage($"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: true);
            return;
        }

        var chk = guardRes.Value;
        DirtyBannerText.Text = chk.Summary;
        DirtyBanner.Background = chk.IsDirty
            ? (Brush)FindResource("WinUiWarningBgBrush")
            : (Brush)FindResource("WinUiSuccessBgBrush");
        DirtyBanner.BorderBrush = chk.IsDirty
            ? new SolidColorBrush(Color.FromRgb(0xE8, 0xD2, 0xA6))
            : new SolidColorBrush(Color.FromRgb(0xC4, 0xE8, 0xD8));
        DirtyBannerText.Foreground = chk.IsDirty
            ? (Brush)FindResource("WinUiWarningTextBrush")
            : (Brush)FindResource("WinUiSuccessTextBrush");
    }

    private void OnRefreshInkCraftChartClick(object sender, RoutedEventArgs e)
    {
        var guardRes = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            dynamic? co = TryGetEmbeddedChartObject(app);
            if (wb is null || co is null)
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中嵌入式墨语图表（不支持独立图表工作表）。" };
            }
            return (EngineActionResult)ExcelChartRefreshEngine.RefreshChart(wb, co);
        }, suspendHostUi: true);

        if (!guardRes.Success || guardRes.Value == null)
        {
            ShowMessage($"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: true);
            return;
        }

        var action = guardRes.Value;
        ShowMessage(action.Success ? action.Message : $"[{action.ErrorCode}] {action.Message}", isError: !action.Success);
        if (action.Success)
        {
            DirtyBannerText.Text = "源数据已同步最新";
            DirtyBanner.Background = (Brush)FindResource("WinUiSuccessBgBrush");
            DirtyBannerText.Foreground = (Brush)FindResource("WinUiSuccessTextBrush");
        }
        PocTaskPaneHost.RefreshPassive(force: true);
    }

    private void OnRestyleInkCraftChartClick(object sender, RoutedEventArgs e)
    {
        _ = ApplySettingsToRuntime();
        var themeId = GetSelectedTag(EditThemeCombo, "fluent_modern");
        var presetId = GetSelectedTag(EditPresetCombo, "standard_report");

        var guardRes = AddInEntry.Guard.Execute(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            dynamic? ws = app.ActiveSheet;
            dynamic? co = TryGetEmbeddedChartObject(app);
            if (wb is null || ws is null || co is null) return "请先选中嵌入式墨语图表。";
            var alt = Convert.ToString(co.ShapeRange.AlternativeText) ?? string.Empty;
            var meta = MetadataEnvelope.TryExtract(alt);
            if (meta == null) return "未检测到墨语元数据。";
            ExcelStyleRollbackManager.CaptureBeforeMutation(wb, ws, co);
            ExcelChartThemeStyler.RestyleChart(co, meta, themeId, presetId);
            meta.ThemeId = themeId;
            meta.CanvasPreset = presetId;
            co.ShapeRange.AlternativeText = MetadataEnvelope.AppendOrReplace(alt, meta);
            return $"已应用主题「{themeId}」与尺寸「{presetId}」（辅助系列已保护，支持撤销样式）。";
        }, suspendHostUi: true);

        ShowMessage(guardRes.Success ? (guardRes.Value ?? "完成") : $"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: !guardRes.Success);
        PocTaskPaneHost.RefreshPassive(force: true);
    }

    private void OnPolishNativeChartClick(object sender, RoutedEventArgs e)
    {
        _ = ApplySettingsToRuntime();
        var themeId = GetSelectedTag(NativeThemeCombo, "fluent_modern");
        var guardRes = AddInEntry.Guard.Execute(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            dynamic? ws = app.ActiveSheet;
            dynamic? co = TryGetEmbeddedChartObject(app);
            if (wb is null || ws is null || co is null) return "请先选中嵌入式图表。";
            ExcelStyleRollbackManager.CaptureBeforeMutation(wb, ws, co);
            ExcelChartAudit.ApplyOneClickPolish(co, themeId);
            return "已完成原生图表 6 项出版级精修（已保存撤销快照）。";
        }, suspendHostUi: true);

        ShowMessage(guardRes.Success ? (guardRes.Value ?? "完成") : $"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: !guardRes.Success);
        PocTaskPaneHost.RefreshPassive(force: true);
    }

    private void OnDirectLabelClick(object sender, RoutedEventArgs e)
    {
        var guardRes = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            dynamic? ws = app.ActiveSheet;
            dynamic? co = TryGetEmbeddedChartObject(app);
            if (wb is null || ws is null || co is null)
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中嵌入式图表。" };
            }
            return (EngineActionResult)ExcelChartAudit.ApplyDirectLabels(wb, ws, co);
        }, suspendHostUi: true);

        if (!guardRes.Success || guardRes.Value == null)
        {
            ShowMessage($"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: true);
            return;
        }
        ShowMessage(guardRes.Value.Success ? guardRes.Value.Message : $"[{guardRes.Value.ErrorCode}] {guardRes.Value.Message}", isError: !guardRes.Value.Success);
        PocTaskPaneHost.RefreshPassive(force: true);
    }

    private void OnQuickExportClick(object sender, RoutedEventArgs e)
    {
        var settings = _settingsStore.Load();
        var defaultExt = string.Equals(settings.DefaultExportFormat, "emf", StringComparison.OrdinalIgnoreCase) ? "emf" : "png";
        using var dlg = new System.Windows.Forms.SaveFileDialog
        {
            Title = $"导出高清图表（{settings.DefaultExportDpi} DPI）",
            Filter = $"高清 PNG ({settings.DefaultExportDpi} DPI)|*.png|无损矢量 EMF|*.emf",
            FilterIndex = defaultExt == "emf" ? 2 : 1,
            FileName = SettingsStore.FormatExportFileName(settings.ExportFileNameTemplate, "Chart", defaultExt)
        };
        if (dlg.ShowDialog() != System.Windows.Forms.DialogResult.OK) return;

        var format = System.IO.Path.GetExtension(dlg.FileName).Equals(".emf", StringComparison.OrdinalIgnoreCase)
            ? ExportImageFormat.Emf
            : ExportImageFormat.Png;

        var guardRes = AddInEntry.Guard.Execute<ChartExportResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? ws = app.ActiveSheet;
            dynamic? co = TryGetEmbeddedChartObject(app);
            if (ws is null || co is null)
            {
                return new ChartExportResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中嵌入式图表。" };
            }
            return ExcelChartExportService.ExportSelectedChart(ws, co, new ChartExportOptions
            {
                OutputPath = dlg.FileName,
                Format = format,
                Dpi = settings.DefaultExportDpi
            });
        }, suspendHostUi: false);

        if (!guardRes.Success || guardRes.Value == null)
        {
            ShowMessage($"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: true);
            return;
        }
        ShowMessage(guardRes.Value.Success ? guardRes.Value.Message : $"[{guardRes.Value.ErrorCode}] {guardRes.Value.Message}", isError: !guardRes.Value.Success);
    }

    private void OnDeleteManagedChartClick(object sender, RoutedEventArgs e)
    {
        var confirmed = WinUiDialogService.ShowConfirm(
            "墨语 · 安全删除",
            "确认安全删除受控图表对象？",
            "此操作将同步删除当前墨语图表（如属于面板图组或 I-MR 图组则整组删除）并清理对应的辅助数据区，不会影响任何无关用户图表。",
            primaryText: "确认删除",
            secondaryText: "取消",
            isDestructive: true);
        if (!confirmed) return;

        var guardRes = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            dynamic? ws = app.ActiveSheet;
            dynamic? co = TryGetEmbeddedChartObject(app);
            if (wb is null || ws is null || co is null)
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E005", Message = "请先选中嵌入式墨语图表。" };
            }
            return (EngineActionResult)ExcelChartRefreshEngine.DeleteManagedObjectOrGroup(wb, ws, co);
        }, suspendHostUi: true);

        if (!guardRes.Success || guardRes.Value == null)
        {
            ShowMessage($"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: true);
            return;
        }

        var action = guardRes.Value;
        ShowMessage(action.Success ? action.Message : $"[{action.ErrorCode}] {action.Message}", isError: !action.Success);
        PocTaskPaneHost.RefreshPassive(force: true);
    }

    private void OnClearRangeVisualClick(object sender, RoutedEventArgs e)
    {
        var rangeName = RangeVisualCombo.SelectedItem as string;
        if (string.IsNullOrWhiteSpace(rangeName))
        {
            ShowMessage("未选择可清除的受控区域微图。", isError: true);
            return;
        }

        var confirmed = WinUiDialogService.ShowConfirm(
            "墨语 · 整区清除",
            $"确认清除区域微图「{rangeName}」？",
            "将清空该 10×10 华夫饼微图单元格内容、条件格式并移除对应命名区域。",
            primaryText: "确认清除",
            secondaryText: "取消",
            isDestructive: true);
        if (!confirmed) return;

        var guardRes = AddInEntry.Guard.Execute<EngineActionResult>(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? wb = app.ActiveWorkbook;
            if (wb is null)
            {
                return new EngineActionResult { Success = false, ErrorCode = "IC-E001", Message = "未检测到活动工作簿。" };
            }
            return (EngineActionResult)ExcelChartRefreshEngine.ClearRangeVisual(wb, rangeName);
        }, suspendHostUi: true);

        if (!guardRes.Success || guardRes.Value == null)
        {
            ShowMessage($"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: true);
            return;
        }

        var action = guardRes.Value;
        ShowMessage(action.Success ? action.Message : $"[{action.ErrorCode}] {action.Message}", isError: !action.Success);
        PocTaskPaneHost.RefreshPassive(force: true);
    }
}
