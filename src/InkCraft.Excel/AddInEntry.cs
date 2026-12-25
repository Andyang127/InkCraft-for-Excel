using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using ExcelDna.Integration;
using InkCraft.Core.Host;
using InkCraft.Excel.Host;
using InkCraft.Excel.Styling;
using InkCraft.Excel.TaskPane;

namespace InkCraft.Excel;

[ComVisible(true)]
[Guid("00024413-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
internal interface IExcelAppEventsSink
{
    [DispId(0x00000622)]
    void WorkbookBeforeClose(object wb, ref bool cancel);
}

[ComVisible(true)]
[ClassInterface(ClassInterfaceType.None)]
internal sealed class ExcelWorkbookCloseSink : IExcelAppEventsSink
{
    public void WorkbookBeforeClose(object wbObj, ref bool cancel)
    {
        try
        {
            dynamic wb = wbObj;
            string? full = Convert.ToString(wb.FullName);
            string? name = Convert.ToString(wb.Name);
            var wbId = !string.IsNullOrWhiteSpace(full) ? full! : (!string.IsNullOrWhiteSpace(name) ? name! : string.Empty);
            if (!string.IsNullOrEmpty(wbId))
            {
                ExcelStyleRollbackManager.ClearWorkbook(wbId);
            }
        }
        catch { /* never disrupt Excel close */ }
    }
}

public sealed class AddInEntry : IExcelAddIn
{
    public static HostCallGuard Guard { get; private set; } = new();
    private IConnectionPoint? _appEventsPoint;
    private int _appEventsCookie;
    private ExcelWorkbookCloseSink? _closeSink;

    public void AutoOpen()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            Guard = new HostCallGuard(new ExcelHostStateController(app));
            TryAttachWorkbookCloseEvent(app);
        }
        catch
        {
            Guard = new HostCallGuard();
        }
    }

    public void AutoClose()
    {
        TryDetachWorkbookCloseEvent();
        ExcelStyleRollbackManager.ClearAll();
        PocTaskPaneHost.DisposePane();
    }

    private void TryAttachWorkbookCloseEvent(object appObj)
    {
        try
        {
            if (appObj is IConnectionPointContainer cpc)
            {
                var iid = typeof(IExcelAppEventsSink).GUID;
                cpc.FindConnectionPoint(ref iid, out var cp);
                if (cp != null)
                {
                    _closeSink = new ExcelWorkbookCloseSink();
                    cp.Advise(_closeSink, out var cookie);
                    _appEventsPoint = cp;
                    _appEventsCookie = cookie;
                }
            }
        }
        catch { /* host may not expose AppEvents in non-interactive mode */ }
    }

    private void TryDetachWorkbookCloseEvent()
    {
        try
        {
            if (_appEventsPoint != null && _appEventsCookie != 0)
            {
                _appEventsPoint.Unadvise(_appEventsCookie);
            }
        }
        catch { /* ignore */ }
        finally
        {
            _appEventsPoint = null;
            _appEventsCookie = 0;
            _closeSink = null;
        }
    }

    public static string InspectActiveContext()
    {
        dynamic app = ExcelDnaUtil.Application;
        _ = app.Ready;

        dynamic? activeChart = null;
        try
        {
            activeChart = app.ActiveChart;
        }
        catch (Exception ex) when (!HostCallGuard.IsBusyException(ex))
        {
            // No active chart
        }

        if (activeChart != null)
        {
            string chartName = Convert.ToString(activeChart.Name) ?? "(未命名图表)";
            int chartType = 0;
            try { chartType = Convert.ToInt32(activeChart.ChartType); }
            catch (Exception ex) when (!HostCallGuard.IsBusyException(ex)) { }
            return $"对象类型：Chart (ActiveChart)\n名称：{chartName}\nChartType：{chartType}";
        }

        dynamic? sel = null;
        try { sel = app.Selection; }
        catch (Exception ex) when (!HostCallGuard.IsBusyException(ex)) { }

        if (sel == null) return "对象类型：无有效选区";

        try
        {
            string address = Convert.ToString(sel.Address) ?? "";
            int rows = Convert.ToInt32(sel.Rows.Count);
            int cols = Convert.ToInt32(sel.Columns.Count);
            string sheetName = Convert.ToString(sel.Worksheet.Name) ?? "";
            return $"对象类型：Range\n工作表：{sheetName}\n地址：{address} ({rows} 行 × {cols} 列)";
        }
        catch (Exception ex) when (!HostCallGuard.IsBusyException(ex))
        {
            return "对象类型：其他图形对象";
        }
    }
}
