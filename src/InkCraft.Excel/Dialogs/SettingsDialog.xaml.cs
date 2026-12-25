using System;
using System.Windows;
using System.Windows.Controls;
using InkCraft.Core.Config;
using InkCraft.Core.Styling;

namespace InkCraft.Excel.Dialogs;

public partial class SettingsDialog : Window
{
    private readonly SettingsStore _store;
    private readonly Func<string> _diagnosticsBuilder;

    public SettingsDialog(SettingsStore store, Func<string> diagnosticsBuilder)
    {
        InitializeComponent();
        _store = store;
        _diagnosticsBuilder = diagnosticsBuilder;
        BindSettings(_store.Load());
    }

    private void BindSettings(InkCraftSettings s)
    {
        SelectTag(CmbAuxMode, s.DefaultAuxMode);
        SelectTag(CmbTheme, ThemeRegistry.NormalizeThemeId(s.DefaultThemeId));
        SelectTag(CmbExportDpi, s.DefaultExportDpi.ToString());
        SelectTag(CmbLogLevel, s.LogLevel);
        ChkIncludeHidden.IsChecked = s.IncludeHiddenRows;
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
        var def = _store.ResetDefaults();
        BindSettings(def);
        MessageBox.Show("已恢复默认设置。", "墨语 · InkCraft", MessageBoxButton.OK, MessageBoxImage.Information);
    }

    private void OnCopyDiagClick(object sender, RoutedEventArgs e)
    {
        try
        {
            Clipboard.SetText(_diagnosticsBuilder());
            MessageBox.Show("已复制脱敏环境诊断信息至剪贴板。", "墨语 · InkCraft", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch
        {
            MessageBox.Show("剪贴板当前被占用，请重试。", "墨语 · InkCraft", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void OnSaveClick(object sender, RoutedEventArgs e)
    {
        var existing = _store.Load();
        var dpi = int.TryParse(GetTag(CmbExportDpi, "300"), out var parsedDpi) ? parsedDpi : 300;
        var updated = new InkCraftSettings
        {
            DefaultAuxMode = GetTag(CmbAuxMode, "sameSheetRight"),
            DefaultThemeId = GetTag(CmbTheme, "fluent_modern"),
            DefaultCanvasPreset = existing.DefaultCanvasPreset,
            DefaultExportDpi = dpi,
            LogLevel = GetTag(CmbLogLevel, "Warn"),
            IncludeHiddenRows = ChkIncludeHidden.IsChecked == true
        };
        _store.Save(updated);
        DialogResult = true;
        Close();
    }
}
