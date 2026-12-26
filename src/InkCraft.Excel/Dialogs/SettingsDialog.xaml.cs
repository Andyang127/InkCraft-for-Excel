using System;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using InkCraft.Core.Config;
using InkCraft.Core.Styling;
using InkCraft.Excel.UI;

namespace InkCraft.Excel.Dialogs;

public partial class SettingsDialog : Window
{
    private readonly SettingsStore _store;
    private readonly Func<string> _diagnosticsBuilder;

    public SettingsDialog(SettingsStore store, Func<string> diagnosticsBuilder, string? initialSection = null)
    {
        InitializeComponent();
        Win11WindowChrome.Apply(this, resizable: true, closeOnEscape: true);

        _store = store;
        _diagnosticsBuilder = diagnosticsBuilder;

        AboutHeroLogo.Source = Win11WindowChrome.LoadEmbeddedImage("brand_logo.png");
        SettingsPathText.Text = _store.SettingsPath;

        BindSettings(_store.Load());
        SelectInitialSection(initialSection);
    }

    private void SelectInitialSection(string? tag)
    {
        if (string.IsNullOrWhiteSpace(tag)) return;
        for (var i = 0; i < NavList.Items.Count; i++)
        {
            if (NavList.Items[i] is ListBoxItem item && string.Equals(item.Tag?.ToString(), tag, StringComparison.OrdinalIgnoreCase))
            {
                NavList.SelectedIndex = i;
                return;
            }
        }
    }

    private void BindSettings(InkCraftSettings s)
    {
        SelectTag(CmbTheme, ThemeRegistry.NormalizeThemeId(s.DefaultThemeId));
        SelectTag(CmbCanvasPreset, s.DefaultCanvasPreset);
        SelectTag(CmbFontFamily, s.DefaultFontFamily);
        ChkAutoPolish.IsChecked = s.AutoApplyPolishOnCreate;
        ChkShowLabels.IsChecked = s.ShowDataLabelsByDefault;

        SelectTag(CmbAuxMode, s.DefaultAuxMode);
        ChkHideAuxSheet.IsChecked = s.HideDedicatedAuxSheet;
        ChkIncludeHidden.IsChecked = s.IncludeHiddenRows;
        SelectTag(CmbRollbackCap, s.StyleRollbackCapacity.ToString());

        SelectTag(CmbExportDpi, s.DefaultExportDpi.ToString());
        SelectTag(CmbExportFormat, s.DefaultExportFormat);
        TxtFileNameTemplate.Text = s.ExportFileNameTemplate;
        SelectTag(CmbFeedbackMode, s.SuccessFeedbackMode);
        ChkAutoOpenPane.IsChecked = s.AutoOpenTaskPaneOnCreate;

        SelectTag(CmbLogLevel, s.LogLevel);

        RenderThemeSwatches(ThemeRegistry.NormalizeThemeId(s.DefaultThemeId));
        UpdateFileNamePreview();
    }

    private void NavList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (PageAppearance == null) return;
        var tag = (NavList.SelectedItem as ListBoxItem)?.Tag?.ToString() ?? "appearance";
        PageAppearance.Visibility = tag == "appearance" ? Visibility.Visible : Visibility.Collapsed;
        PageData.Visibility = tag == "data" ? Visibility.Visible : Visibility.Collapsed;
        PageExport.Visibility = tag == "export" ? Visibility.Visible : Visibility.Collapsed;
        PageDiagnostics.Visibility = tag == "diagnostics" ? Visibility.Visible : Visibility.Collapsed;
        PageAbout.Visibility = tag == "about" ? Visibility.Visible : Visibility.Collapsed;
    }

    private void CmbTheme_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (ThemeSwatchesPanel == null) return;
        RenderThemeSwatches(GetTag(CmbTheme, "fluent_modern"));
    }

    private void RenderThemeSwatches(string themeId)
    {
        ThemeSwatchesPanel.Children.Clear();
        var theme = ThemeRegistry.GetTheme(themeId);
        foreach (var hex in theme.SeriesHex)
        {
            ThemeSwatchesPanel.Children.Add(new Border
            {
                Width = 18,
                Height = 14,
                CornerRadius = new CornerRadius(4),
                Margin = new Thickness(0, 0, 5, 0),
                BorderBrush = new SolidColorBrush(Color.FromArgb(0x22, 0x1F, 0x24, 0x2D)),
                BorderThickness = new Thickness(1),
                Background = (SolidColorBrush)new BrushConverter().ConvertFromString(hex)!,
                ToolTip = hex
            });
        }
        ThemeSwatchesPanel.Children.Add(new TextBlock
        {
            Text = $"主色 {theme.SeriesHex[0]} · 告警 {theme.AlertHex}",
            FontSize = 10.5,
            Foreground = (Brush)FindResource("WinUiTextMutedBrush"),
            VerticalAlignment = VerticalAlignment.Center,
            Margin = new Thickness(6, 0, 0, 0)
        });
    }

    private void TxtFileNameTemplate_TextChanged(object sender, TextChangedEventArgs e) => UpdateFileNamePreview();

    private void CmbExportFormat_SelectionChanged(object sender, SelectionChangedEventArgs e) => UpdateFileNamePreview();

    private void UpdateFileNamePreview()
    {
        if (FileNamePreviewText == null || TxtFileNameTemplate == null) return;
        var ext = GetTag(CmbExportFormat, "png");
        var sample = SettingsStore.FormatExportFileName(TxtFileNameTemplate.Text, "pareto", ext);
        FileNamePreviewText.Text = $"命名示例：{sample}";
    }

    private static void SelectTag(ComboBox combo, string tag)
    {
        foreach (var item in combo.Items)
        {
            if (item is ComboBoxItem cbi && string.Equals(cbi.Tag?.ToString(), tag, StringComparison.OrdinalIgnoreCase))
            {
                combo.SelectedItem = cbi;
                return;
            }
        }
        if (combo.Items.Count > 0) combo.SelectedIndex = 0;
    }

    private static string GetTag(ComboBox combo, string fallback) =>
        (combo.SelectedItem as ComboBoxItem)?.Tag?.ToString() ?? fallback;

    private void OnResetClick(object sender, RoutedEventArgs e)
    {
        var confirmed = WinUiDialogService.ShowConfirm(
            "恢复全部默认设置",
            "确认将所有偏好设置还原为默认值？",
            "此操作会覆盖您自定义的配色主题、辅助区位置、导出分辨率与命名模板，但不会影响任何已生成的工作簿图表。",
            primaryText: "确认恢复默认",
            secondaryText: "取消",
            isDestructive: true);
        if (!confirmed) return;

        var def = _store.ResetDefaults();
        BindSettings(def);
        InlineStatusText.Text = "✓ 已恢复全部默认设置";
    }

    private void OnOpenLogFolderClick(object sender, RoutedEventArgs e)
    {
        try
        {
            var dir = Path.GetDirectoryName(_store.SettingsPath);
            if (!string.IsNullOrEmpty(dir))
            {
                Directory.CreateDirectory(dir);
                Process.Start(new ProcessStartInfo { FileName = dir, UseShellExecute = true });
            }
        }
        catch (Exception ex)
        {
            WinUiDialogService.ShowWarning("打开目录失败", $"无法打开本地配置目录：{ex.Message}");
        }
    }

    private void OnCopyDiagClick(object sender, RoutedEventArgs e) =>
        CopyWithStatus(_diagnosticsBuilder(), "✓ 已复制脱敏环境诊断信息至剪贴板");

    private void OnCopyEmailClick(object sender, RoutedEventArgs e) =>
        CopyWithStatus("ypj127@163.com", "✓ 已复制联系邮箱 ypj127@163.com");

    private void OnCopyRepoClick(object sender, RoutedEventArgs e) =>
        CopyWithStatus("https://github.com/Andyang127/InkCraft-for-Excel", "✓ 已复制 GitHub 仓库地址");

    private void CopyWithStatus(string text, string okMsg)
    {
        try
        {
            Clipboard.SetText(text);
            InlineStatusText.Text = okMsg;
        }
        catch
        {
            WinUiDialogService.ShowWarning("剪贴板被占用", "剪贴板当前正被其他程序占用，请稍后重试。");
        }
    }

    private void OnSaveClick(object sender, RoutedEventArgs e)
    {
        var dpi = int.TryParse(GetTag(CmbExportDpi, "300"), out var parsedDpi) ? parsedDpi : 300;
        var cap = int.TryParse(GetTag(CmbRollbackCap, "20"), out var parsedCap) ? parsedCap : 20;
        var updated = new InkCraftSettings
        {
            DefaultAuxMode = GetTag(CmbAuxMode, "sameSheetRight"),
            DefaultThemeId = GetTag(CmbTheme, "fluent_modern"),
            DefaultCanvasPreset = GetTag(CmbCanvasPreset, "standard_report"),
            DefaultExportDpi = dpi,
            LogLevel = GetTag(CmbLogLevel, "Warn"),
            IncludeHiddenRows = ChkIncludeHidden.IsChecked == true,
            DefaultFontFamily = GetTag(CmbFontFamily, "Microsoft YaHei UI"),
            AutoApplyPolishOnCreate = ChkAutoPolish.IsChecked == true,
            ShowDataLabelsByDefault = ChkShowLabels.IsChecked == true,
            HideDedicatedAuxSheet = ChkHideAuxSheet.IsChecked == true,
            StyleRollbackCapacity = cap,
            DefaultExportFormat = GetTag(CmbExportFormat, "png"),
            ExportFileNameTemplate = TxtFileNameTemplate.Text?.Trim() ?? "InkCraft_{ChartType}_{Date}",
            SuccessFeedbackMode = GetTag(CmbFeedbackMode, "toast"),
            AutoOpenTaskPaneOnCreate = ChkAutoOpenPane.IsChecked == true
        };
        _store.Save(updated);
        DialogResult = true;
        Close();
    }

    private void OnCloseClick(object sender, RoutedEventArgs e)
    {
        DialogResult = false;
        Close();
    }
}
