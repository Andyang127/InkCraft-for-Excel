using System;
using System.Diagnostics;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;

namespace InkCraft.Excel.TaskPane;

public partial class PocTaskPaneControl : UserControl
{
    public PocTaskPaneControl()
    {
        InitializeComponent();
        Loaded += (_, _) => UpdateDpiInfo();
    }

    public void UpdateContext(string summary, long elapsedMs)
    {
        if (!Dispatcher.CheckAccess())
        {
            Dispatcher.BeginInvoke(new Action(() => UpdateContext(summary, elapsedMs)));
            return;
        }

        StatusText.Text = summary;
        LatencyText.Text = $"同步耗时：{elapsedMs} ms";
        GuardResultText.Text = string.Empty;
        UpdateDpiInfo();
    }

    private void UpdateDpiInfo()
    {
        var dpi = VisualTreeHelper.GetDpi(this);
        DpiText.Text = $"DPI 缩放：{Math.Round(dpi.DpiScaleX * 100)}% ({dpi.PixelsPerInchX:0} DPI)";
    }

    private void OnRefreshClick(object sender, RoutedEventArgs e)
    {
        var sw = Stopwatch.StartNew();
        var result = AddInEntry.Guard.Execute(() => AddInEntry.InspectActiveContext());
        sw.Stop();

        if (!result.Success)
        {
            GuardResultText.Text = $"[{result.ErrorCode}] {result.ErrorMessage}";
            LatencyText.Text = $"探活耗时：{sw.ElapsedMilliseconds} ms";
            return;
        }

        UpdateContext(result.Value ?? string.Empty, sw.ElapsedMilliseconds);
    }
}
