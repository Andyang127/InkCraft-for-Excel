using System;
using ExcelDna.Integration;
using InkCraft.Core.Host;
using InkCraft.Excel.Host;
using InkCraft.Excel.TaskPane;

namespace InkCraft.Excel;

public sealed class AddInEntry : IExcelAddIn
{
    public static HostCallGuard Guard { get; private set; } = new();

    public void AutoOpen()
    {
        try
        {
            dynamic app = ExcelDnaUtil.Application;
            Guard = new HostCallGuard(new ExcelHostStateController(app));
        }
        catch
        {
            Guard = new HostCallGuard();
        }
    }

    public void AutoClose()
    {
        PocTaskPaneHost.DisposePane();
    }

    public static string InspectActiveContext()
    {
        dynamic app = ExcelDnaUtil.Application;
        // Probe lightweight host responsiveness first so edit-mode COM rejection propagates immediately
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
            try
            {
                chartType = Convert.ToInt32(activeChart.ChartType);
            }
            catch (Exception ex) when (!HostCallGuard.IsBusyException(ex))
            {
                // Ignore non-busy chart type lookup failures
            }
            return $"对象类型：Chart (ActiveChart)\n名称：{chartName}\nChartType：{chartType}";
        }

        dynamic? sel = null;
        try
        {
            sel = app.Selection;
        }
        catch (Exception ex) when (!HostCallGuard.IsBusyException(ex))
        {
            // No valid selection
        }

        if (sel == null)
        {
            return "对象类型：无有效选区";
        }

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
