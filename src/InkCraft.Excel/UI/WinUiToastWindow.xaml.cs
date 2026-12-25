using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;
using ExcelDna.Integration;

namespace InkCraft.Excel.UI;

public partial class WinUiToastWindow : Window
{
    [StructLayout(LayoutKind.Sequential)]
    private struct NativeRect
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [DllImport("user32.dll")]
    private static extern bool GetWindowRect(IntPtr hWnd, out NativeRect lpRect);

    private readonly DispatcherTimer _timer;

    public WinUiToastWindow(string title, string body, WinUiDialogSeverity severity = WinUiDialogSeverity.Success, int durationMs = 3600)
    {
        InitializeComponent();
        Win11WindowChrome.Apply(this, resizable: false, closeOnEscape: true, attachExcelOwner: true);
        WindowStartupLocation = WindowStartupLocation.Manual;

        ToastTitle.Text = title;
        ToastBody.Text = body;

        ApplySeverityVisual(severity);

        Loaded += (_, _) => PositionNearHostRibbon();

        _timer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(Math.Max(1600, durationMs)) };
        _timer.Tick += (_, _) =>
        {
            _timer.Stop();
            try { Close(); } catch { /* ignore */ }
        };
        Closed += (_, _) => _timer.Stop();
        _timer.Start();
    }

    private void ApplySeverityVisual(WinUiDialogSeverity severity)
    {
        switch (severity)
        {
            case WinUiDialogSeverity.Warning:
                CardRoot.Background = new SolidColorBrush(Color.FromRgb(0xFF, 0xFB, 0xF0));
                CardRoot.BorderBrush = new SolidColorBrush(Color.FromRgb(0xF4, 0xDC, 0xA8));
                Background = CardRoot.Background;
                IconCircle.Background = (Brush)FindResource("WinUiWarningTextBrush");
                IconGlyph.Text = "!";
                break;
            case WinUiDialogSeverity.Error:
                CardRoot.Background = new SolidColorBrush(Color.FromRgb(0xFE, 0xF3, 0xF4));
                CardRoot.BorderBrush = new SolidColorBrush(Color.FromRgb(0xF2, 0xC4, 0xC9));
                Background = CardRoot.Background;
                IconCircle.Background = (Brush)FindResource("WinUiErrorTextBrush");
                IconGlyph.Text = "×";
                break;
            case WinUiDialogSeverity.Info:
                CardRoot.Background = new SolidColorBrush(Color.FromRgb(0xF2, 0xF8, 0xFD));
                CardRoot.BorderBrush = new SolidColorBrush(Color.FromRgb(0xC5, 0xDF, 0xF6));
                Background = CardRoot.Background;
                IconCircle.Background = (Brush)FindResource("WinUiAccentBrush");
                IconGlyph.Text = "i";
                break;
            default:
                CardRoot.Background = new SolidColorBrush(Color.FromRgb(0xF3, 0xFB, 0xF7));
                CardRoot.BorderBrush = new SolidColorBrush(Color.FromRgb(0xB7, 0xE4, 0xCE));
                Background = CardRoot.Background;
                IconCircle.Background = (Brush)FindResource("WinUiSuccessTextBrush");
                IconGlyph.Text = "✓";
                break;
        }
    }

    private void PositionNearHostRibbon()
    {
        try
        {
            var dpi = VisualTreeHelper.GetDpi(this);
            var scaleX = dpi.DpiScaleX > 0 ? dpi.DpiScaleX : 1.0;
            var scaleY = dpi.DpiScaleY > 0 ? dpi.DpiScaleY : 1.0;
            var w = ActualWidth > 0 ? ActualWidth : Width;
            var h = ActualHeight > 0 ? ActualHeight : 76;

            try
            {
                var hwnd = ExcelDnaUtil.WindowHandle;
                if (hwnd != IntPtr.Zero && GetWindowRect(hwnd, out var rect) && rect.Right > rect.Left && rect.Bottom > rect.Top)
                {
                    var hostLeft = rect.Left / scaleX;
                    var hostTop = rect.Top / scaleY;
                    var hostRight = rect.Right / scaleX;
                    var hostBottom = rect.Bottom / scaleY;

                    // Anchor cleanly inside the active Excel window's top-right area just below the Ribbon
                    Left = Math.Max(hostLeft + 16, hostRight - w - 28);
                    Top = Math.Min(Math.Max(hostTop + 150, hostTop + 24), Math.Max(hostTop + 24, hostBottom - h - 24));
                    return;
                }
            }
            catch
            {
                // Fall back to primary monitor work area when outside live Excel
            }

            var area = SystemParameters.WorkArea;
            Left = area.Right - w - 24;
            Top = area.Top + 24;
        }
        catch { /* ignore */ }
    }

    private void Window_MouseLeftButtonUp(object sender, MouseButtonEventArgs e)
    {
        _timer.Stop();
        try { Close(); } catch { /* ignore */ }
    }
}
