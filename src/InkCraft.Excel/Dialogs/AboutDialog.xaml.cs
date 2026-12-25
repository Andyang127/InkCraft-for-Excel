using System.Windows;

namespace InkCraft.Excel.Dialogs;

public partial class AboutDialog : Window
{
    private readonly string _diagnostics;

    public AboutDialog(string appVersion, string redactedDiagnostics)
    {
        InitializeComponent();
        VersionBadgeText.Text = $"v{appVersion}";
        _diagnostics = redactedDiagnostics;
        DiagnosticsBox.Text = redactedDiagnostics;
    }

    private void OnCopyClick(object sender, RoutedEventArgs e)
    {
        try
        {
            Clipboard.SetText(_diagnostics);
            CopyStatusText.Text = "已复制脱敏诊断信息至剪贴板。";
        }
        catch
        {
            CopyStatusText.Text = "剪贴板当前被占用，请重试。";
        }
    }

    private void OnCloseClick(object sender, RoutedEventArgs e) => Close();
}
