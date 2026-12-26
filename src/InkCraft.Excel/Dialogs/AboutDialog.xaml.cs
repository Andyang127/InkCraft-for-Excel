using System.Windows;
using InkCraft.Excel.UI;

namespace InkCraft.Excel.Dialogs;

public partial class AboutDialog : Window
{
    private readonly string _diagnostics;

    public AboutDialog(string appVersion, string redactedDiagnostics)
    {
        InitializeComponent();
        Win11WindowChrome.Apply(this, resizable: false, closeOnEscape: true);

        HeroLogo.Source = Win11WindowChrome.LoadEmbeddedImage("brand_logo.png");
        VersionBadgeText.Text = $"v{appVersion}";
        _diagnostics = redactedDiagnostics;
        DiagnosticsBox.Text = redactedDiagnostics;
    }

    private void OnCopyClick(object sender, RoutedEventArgs e)
    {
        try
        {
            Clipboard.SetText(_diagnostics);
            CopyStatusText.Text = "✓ 已复制脱敏诊断信息至剪贴板";
        }
        catch
        {
            CopyStatusText.Text = "剪贴板当前被占用，请重试。";
        }
    }

    private void OnCopyRepoClick(object sender, RoutedEventArgs e)
    {
        try
        {
            Clipboard.SetText("https://github.com/Andyang127/InkCraft-for-Excel");
            CopyStatusText.Text = "✓ 已复制 GitHub 仓库地址";
        }
        catch
        {
            CopyStatusText.Text = "剪贴板当前被占用，请重试。";
        }
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
