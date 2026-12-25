using System;
using System.Text.RegularExpressions;

namespace InkCraft.Excel.Engine;

public sealed class ChartVisualState
{
    public double Left { get; set; }
    public double Top { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }
    public bool HasTitle { get; set; }
    public string TitleText { get; set; } = string.Empty;
    public string UserAltTextPrefix { get; set; } = string.Empty;
}

public static class ExcelChartStatePreserver
{
    private static readonly Regex MetaBlockRegex = new(@"<!--INKCRAFT:[\s\S]*?-->", RegexOptions.Compiled);

    public static ChartVisualState Capture(dynamic chartObject)
    {
        var state = new ChartVisualState();
        try
        {
            state.Left = Convert.ToDouble(chartObject.Left);
            state.Top = Convert.ToDouble(chartObject.Top);
            state.Width = Convert.ToDouble(chartObject.Width);
            state.Height = Convert.ToDouble(chartObject.Height);
        }
        catch { /* ignore */ }

        try
        {
            dynamic ch = chartObject.Chart;
            state.HasTitle = Convert.ToBoolean(ch.HasTitle);
            if (state.HasTitle)
            {
                state.TitleText = Convert.ToString(ch.ChartTitle.Text) ?? string.Empty;
            }
        }
        catch { /* ignore */ }

        try
        {
            var rawAlt = Convert.ToString(chartObject.ShapeRange.AlternativeText) ?? string.Empty;
            state.UserAltTextPrefix = MetaBlockRegex.Replace(rawAlt, string.Empty).Trim();
        }
        catch { /* ignore */ }

        return state;
    }

    public static void Restore(dynamic chartObject, ChartVisualState state)
    {
        try
        {
            if (state.Width > 0 && state.Height > 0)
            {
                chartObject.Left = state.Left;
                chartObject.Top = state.Top;
                chartObject.Width = state.Width;
                chartObject.Height = state.Height;
            }
        }
        catch { /* ignore */ }

        try
        {
            if (state.HasTitle && !string.IsNullOrEmpty(state.TitleText))
            {
                chartObject.Chart.HasTitle = true;
                chartObject.Chart.ChartTitle.Text = state.TitleText;
            }
            else if (!state.HasTitle)
            {
                chartObject.Chart.HasTitle = false;
            }
        }
        catch { /* ignore */ }
    }
}
