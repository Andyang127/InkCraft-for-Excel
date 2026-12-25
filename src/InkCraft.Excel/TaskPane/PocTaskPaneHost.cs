using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using ExcelDna.Integration.CustomUI;

namespace InkCraft.Excel.TaskPane;

[ComVisible(true)]
public sealed class PocTaskPaneWinFormsHost : UserControl
{
    public PocTaskPaneControl WpfControl { get; }

    public PocTaskPaneWinFormsHost()
    {
        WpfControl = new PocTaskPaneControl();
        var host = new ElementHost
        {
            Dock = DockStyle.Fill,
            Child = WpfControl
        };
        Controls.Add(host);
    }
}

public static class PocTaskPaneHost
{
    private static CustomTaskPane? _pane;
    private static PocTaskPaneWinFormsHost? _host;
    private static Timer? _pollTimer;
    private static string _lastSignature = string.Empty;

    public static void Toggle()
    {
        if (_pane == null)
        {
            _host = new PocTaskPaneWinFormsHost();
            _pane = CustomTaskPaneFactory.CreateCustomTaskPane(_host, "墨语 · PoC 自检窗格");
            _pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
            _pane.Width = 320;
            _pane.Visible = true;
            StartSyncTimer();
            RefreshPassive();
        }
        else
        {
            _pane.Visible = !_pane.Visible;
            if (_pane.Visible)
            {
                RefreshPassive();
            }
        }
    }

    public static void RefreshPassive()
    {
        if (_pane == null || !_pane.Visible || _host == null)
        {
            return;
        }

        // Passive sync MUST be non-blocking (0 retries / 0 ms sleep) so cell-edit mode never freezes Excel UI
        var sw = Stopwatch.StartNew();
        var res = AddInEntry.Guard.TryExecuteNonBlocking(() => AddInEntry.InspectActiveContext());
        sw.Stop();
        if (res.Success && res.Value != null && !string.Equals(res.Value, _lastSignature, StringComparison.Ordinal))
        {
            _lastSignature = res.Value;
            _host.WpfControl.UpdateContext(res.Value, sw.ElapsedMilliseconds);
        }
    }

    private static void StartSyncTimer()
    {
        if (_pollTimer != null) return;
        _pollTimer = new Timer { Interval = 250 };
        _pollTimer.Tick += (_, _) =>
        {
            if (_pane != null && _pane.Visible)
            {
                RefreshPassive();
            }
        };
        _pollTimer.Start();
    }

    public static void DisposePane()
    {
        if (_pollTimer != null)
        {
            _pollTimer.Stop();
            _pollTimer.Dispose();
            _pollTimer = null;
        }
        if (_pane != null)
        {
            try { _pane.Delete(); } catch { /* ignore on shutdown */ }
            _pane = null;
        }
        _host = null;
    }
}
