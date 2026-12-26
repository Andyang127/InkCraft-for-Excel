using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;
using InkCraft.Excel.Engine;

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
            EnsureVisible();
        }
        else
        {
            _pane.Visible = !_pane.Visible;
            if (_pane.Visible)
            {
                RefreshPassive(force: true);
            }
        }
    }

    public static void EnsureVisible()
    {
        if (_pane == null)
        {
            _host = new PocTaskPaneWinFormsHost();
            _pane = CustomTaskPaneFactory.CreateCustomTaskPane(_host, "墨语工作台");
            _pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
            _pane.Width = 340;
            _pane.Visible = true;
            StartSyncTimer();
            RefreshPassive(force: true);
        }
        else
        {
            if (!_pane.Visible)
            {
                _pane.Visible = true;
            }
            RefreshPassive(force: true);
        }
    }

    public static ExcelPaneSnapshot CaptureCurrentSnapshot()
    {
        dynamic app = ExcelDnaUtil.Application;
        // Important #10: Probe app.Ready first so COM busy (edit mode) bubbles cleanly to HostCallGuard instead of resetting pane to 'empty'
        _ = app.Ready;

        var rangeNames = CollectRangeVisualNames(app);
        var rvSig = string.Join(",", rangeNames);

        dynamic? activeChart = null;
        try { activeChart = app.ActiveChart; } catch (Exception ex) when (!HostCallGuard.IsBusyException(ex)) { /* no active chart */ }

        if (activeChart != null)
        {
            string chartName = "(未命名图表)";
            try { chartName = Convert.ToString(activeChart.Name) ?? chartName; } catch (Exception ex) when (!HostCallGuard.IsBusyException(ex)) { /* ignore */ }

            // Guard standalone ChartSheet (Parent is Workbook, has no ShapeRange)
            InkCraftMetadata? meta = null;
            try
            {
                dynamic parent = activeChart.Parent;
                var alt = Convert.ToString(parent.ShapeRange.AlternativeText) ?? string.Empty;
                meta = MetadataEnvelope.TryExtract(alt);
            }
            catch (Exception ex) when (!HostCallGuard.IsBusyException(ex)) { /* standalone chart sheet or no alt text */ }

            if (meta != null)
            {
                return new ExcelPaneSnapshot
                {
                    Mode = "inkcraft_chart",
                    Title = $"墨语图表 · {meta.ChartType}",
                    Summary = $"源区：{meta.SourceSheet?.Name}!{meta.SourceRange}\n模式：{meta.RefreshMode}",
                    Metadata = meta,
                    RangeVisualNames = rangeNames,
                    Signature = $"ic|{meta.Id}|{meta.ThemeId}|{meta.CanvasPreset}|{meta.SourceFingerprint}|{rvSig}"
                };
            }

            ChartAuditReport report = ExcelChartAudit.Audit(activeChart);
            var lines = string.Join("\n", report.Items.Select(i => $"{(i.Passed ? "✔" : "✘")} {i.Label}"));
            return new ExcelPaneSnapshot
            {
                Mode = "native_chart",
                Title = $"原生图表 · 通过 {report.PassCount} / 6 项规范",
                Summary = $"名称：{chartName}",
                AuditText = lines,
                RangeVisualNames = rangeNames,
                Signature = $"nat|{chartName}|{report.PassCount}|{rvSig}"
            };
        }

        dynamic? sel = null;
        try { sel = app.Selection; } catch (Exception ex) when (!HostCallGuard.IsBusyException(ex)) { /* none */ }
        if (sel != null)
        {
            try
            {
                string addr = Convert.ToString(sel.Address) ?? string.Empty;
                string sheet = Convert.ToString(sel.Worksheet.Name) ?? string.Empty;
                int rows = Convert.ToInt32(sel.Rows.Count);
                int cols = Convert.ToInt32(sel.Columns.Count);
                return new ExcelPaneSnapshot
                {
                    Mode = "range",
                    Title = $"数据选区 · {sheet}",
                    Summary = $"区域：{addr}（{rows} 行 × {cols} 列）",
                    RangeVisualNames = rangeNames,
                    Signature = $"rng|{sheet}|{addr}|{rows}x{cols}|{rvSig}"
                };
            }
            catch (Exception ex) when (!HostCallGuard.IsBusyException(ex)) { /* non-range selection */ }
        }

        return new ExcelPaneSnapshot
        {
            Mode = "empty",
            Title = "等待选区或图表切换...",
            Summary = "请选中数据区域或任意图表对象",
            RangeVisualNames = rangeNames,
            Signature = $"empty|{rvSig}"
        };
    }

    private static List<string> CollectRangeVisualNames(dynamic app)
    {
        var list = new List<string>();
        try
        {
            dynamic? wb = app.ActiveWorkbook;
            if (wb is null) return list;
            var count = Convert.ToInt32(wb.Names.Count);
            for (var i = 1; i <= count; i++)
            {
                dynamic nm = wb.Names.Item(i);
                var name = Convert.ToString(nm.Name) ?? string.Empty;
                if (name.StartsWith("_InkCraft_Range_", StringComparison.OrdinalIgnoreCase))
                {
                    list.Add(name);
                }
            }
        }
        catch { /* ignore */ }
        return list;
    }

    public static void RefreshPassive(bool force = false)
    {
        if (_pane == null || !_pane.Visible || _host == null)
        {
            return;
        }

        // Non-blocking passive sync (0 retries / 0 ms sleep) so cell-edit mode never freezes Excel UI
        var sw = Stopwatch.StartNew();
        var res = AddInEntry.Guard.TryExecuteNonBlocking(() => CaptureCurrentSnapshot());
        sw.Stop();
        if (res.Success && res.Value != null && (force || !string.Equals(res.Value.Signature, _lastSignature, StringComparison.Ordinal)))
        {
            _lastSignature = res.Value.Signature;
            _host.WpfControl.ApplySnapshot(res.Value, sw.ElapsedMilliseconds);
        }
    }

    private static void StartSyncTimer()
    {
        if (_pollTimer != null) return;
        _pollTimer = new Timer { Interval = 300 };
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
            try { _pane.Delete(); } catch { /* ignore */ }
            _pane = null;
        }
        _host = null;
    }
}
