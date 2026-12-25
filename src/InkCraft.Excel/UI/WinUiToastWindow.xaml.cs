using System;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace InkCraft.Excel.UI;

public partial class WinUiToastWindow : Window
{
    private readonly DispatcherTimer _timer;

    public WinUiToastWindow(string title, string body, WinUiDialogSeverity severity = WinUiDialogSeverity.Success, int durationMs = 2800)
    {
        InitializeComponent();
        Win11WindowChrome.Apply(this, resizable: false, closeOnEscape: true, attachExcelOwner: false);

        ToastTitle.Text = title;
        ToastBody.Text = body;

        AccentStripe.Background = severity switch
        {
            WinUiDialogSeverity.Warning => (Brush)FindResource("WinUiWarningTextBrush"),
            WinUiDialogSeverity.Error => (Brush)FindResource("WinUiErrorTextBrush"),
            WinUiDialogSeverity.Info => (Brush)FindResource("WinUiAccentBrush"),
            _ => (Brush)FindResource("WinUiSuccessTextBrush")
        };

        Loaded += (_, _) => PositionBottomRight();

        _timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(Math.Max(1200, durationMs)) };
        _timer.Tick += (_, _) =>
        {
            _timer.Stop();
            try { Close(); } catch { /* ignore */ }
        };
        Closed += (_, _) => _timer.Stop();
        _timer.Start();
    }

    private void PositionBottomRight()
    {
        try
        {
            var area = SystemParameters.WorkArea;
            Left = area.Right - ActualWidth - 20;
            Top = area.Bottom - ActualHeight - 20;
        }
        catch { /* ignore */ }
    }

    private void Window_MouseLeftButtonUp(object sender, MouseButtonEventArgs e)
    {
        _timer.Stop();
        try { Close(); } catch { /* ignore */ }
    }
}
