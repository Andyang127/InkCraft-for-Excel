using System;
using System.Diagnostics;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using ExcelDna.Integration;
using InkCraft.Core.Metadata;
using InkCraft.Core.Styling;
using InkCraft.Excel.Engine;
using InkCraft.Excel.Styling;

namespace InkCraft.Excel.TaskPane;

public sealed class ExcelPaneSnapshot
{
    public string Mode { get; set; } = "empty"; // empty | range | inkcraft_chart | native_chart
    public string Title { get; set; } = string.Empty;
    public string Summary { get; set; } = string.Empty;
    public string Signature { get; set; } = string.Empty;
    public InkCraftMetadata? Metadata { get; set; }
    public string AuditText { get; set; } = string.Empty;
}

public partial class PocTaskPaneControl : UserControl
{
    public PocTaskPaneControl()
    {
        InitializeComponent();
        Loaded += (_, _) => UpdateDpiInfo();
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
            DirtyBannerText.Text = "源数据状态待检（点击检测或直接无损刷新）";
            DirtyBanner.Background = new SolidColorBrush(Color.FromRgb(0xE7, 0xF6, 0xEF));
            DirtyBanner.BorderBrush = new SolidColorBrush(Color.FromRgb(0xC4, 0xE8, 0xD8));
            DirtyBannerText.Foreground = new SolidColorBrush(Color.FromRgb(0x1E, 0x7E, 0x57));
        }
        else if (snap.Mode == "native_chart")
        {
            AuditSummaryText.Text = snap.AuditText;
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
        var req = new CreateChartRequest
        {
            ChartType = GetSelectedTag(ChartTypeCombo, "bar_reverse"),
            ThemeId = GetSelectedTag(CreateThemeCombo, "fluent_modern"),
            CanvasPreset = GetSelectedTag(CreatePresetCombo, "standard_report"),
            AuxMode = GetSelectedTag(CreateAuxModeCombo, "dedicatedSheet")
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
            return (EngineActionResult)ExcelChartRefreshEngine.CreateFromSelection(wb, ws, sel, req);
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
        var themeId = GetSelectedTag(EditThemeCombo, "fluent_modern");
        var presetId = GetSelectedTag(EditPresetCombo, "standard_report");

        var guardRes = AddInEntry.Guard.Execute(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? co = TryGetEmbeddedChartObject(app);
            if (co is null) return "请先选中嵌入式墨语图表。";
            var alt = Convert.ToString(co.ShapeRange.AlternativeText) ?? string.Empty;
            var meta = MetadataEnvelope.TryExtract(alt);
            if (meta == null) return "未检测到墨语元数据。";
            ExcelChartThemeStyler.RestyleChart(co, meta, themeId, presetId);
            meta.ThemeId = themeId;
            meta.CanvasPreset = presetId;
            co.ShapeRange.AlternativeText = MetadataEnvelope.AppendOrReplace(alt, meta);
            return $"已应用主题「{themeId}」与尺寸「{presetId}」（辅助系列已保护）。";
        }, suspendHostUi: true);

        ShowMessage(guardRes.Success ? (guardRes.Value ?? "完成") : $"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: !guardRes.Success);
        PocTaskPaneHost.RefreshPassive(force: true);
    }

    private void OnPolishNativeChartClick(object sender, RoutedEventArgs e)
    {
        var themeId = GetSelectedTag(NativeThemeCombo, "fluent_modern");
        var guardRes = AddInEntry.Guard.Execute(() =>
        {
            dynamic app = ExcelDnaUtil.Application;
            dynamic? co = TryGetEmbeddedChartObject(app);
            if (co is null) return "请先选中嵌入式图表。";
            ExcelChartAudit.ApplyOneClickPolish(co, themeId);
            return "已完成原生图表 6 项出版级精修。";
        }, suspendHostUi: true);

        ShowMessage(guardRes.Success ? (guardRes.Value ?? "完成") : $"[{guardRes.ErrorCode}] {guardRes.ErrorMessage}", isError: !guardRes.Success);
        PocTaskPaneHost.RefreshPassive(force: true);
    }
}
