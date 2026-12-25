using System;
using System.Collections.Generic;
using System.Linq;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;
using InkCraft.Core.Styling;
using InkCraft.Excel.Engine;

namespace InkCraft.Excel.Styling;

public static class ExcelStyleRollbackManager
{
    private const int XlCategory = 1;
    private const int XlValue = 2;
    private const int XlPrimary = 1;
    private const int XlSecondary = 2;
    private static readonly StyleSnapshotStore Store = new(capacity: 20);

    public static void ClearWorkbook(string workbookId) => Store.RemoveByWorkbook(workbookId);

    public static void ClearAll() => Store.Clear();

    public static void ApplyCapacity(int capacity) => Store.SetCapacity(capacity);

    public static void CaptureBeforeMutation(dynamic wb, dynamic sheet, dynamic chartObj)
    {
        var (key, meta) = BuildKeyForChart((object)wb, (object)sheet, (object)chartObj);
        if (meta != null && string.Equals(meta.ObjectModel, "RangeVisual", StringComparison.OrdinalIgnoreCase)) return;

        if (meta != null && !string.IsNullOrWhiteSpace(meta.GroupId))
        {
            var groupSnap = new ChartStyleSnapshot();
            foreach (var member in FindGroupMembers((object)sheet, meta.GroupId!))
            {
                string mName = SafeChartName((object)member);
                groupSnap.GroupMembers[mName] = CaptureSingleChart(member, ExtractMeta((object)member));
            }
            Store.Put(key, groupSnap);
            return;
        }

        Store.Put(key, CaptureSingleChart(chartObj, meta));
    }

    public static EngineActionResult RestoreSelected(dynamic wb, dynamic sheet, dynamic chartObj)
    {
        var (key, meta) = BuildKeyForChart((object)wb, (object)sheet, (object)chartObj);
        if (meta != null && string.Equals(meta.ObjectModel, "RangeVisual", StringComparison.OrdinalIgnoreCase))
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.UnsupportedObjectType, Message = "区域微图（华夫饼）不支持样式回滚。" };
        }

        if (!Store.TryGet(key, out var snap) || snap == null)
        {
            return new EngineActionResult { Success = false, ErrorCode = ErrorCodes.NoSupportedObjectSelected, Message = "当前图表尚无可用的样式快照可供恢复。" };
        }

        if (meta != null && !string.IsNullOrWhiteSpace(meta.GroupId) && snap.GroupMembers.Count > 0)
        {
            var restored = 0;
            foreach (var member in FindGroupMembers((object)sheet, meta.GroupId!))
            {
                var mName = SafeChartName((object)member);
                if (snap.GroupMembers.TryGetValue(mName, out ChartStyleSnapshot? memberSnap) && memberSnap != null)
                {
                    RestoreSingleChart(member, ExtractMeta((object)member), memberSnap);
                    restored++;
                }
            }
            return new EngineActionResult { Success = true, Message = $"已恢复整组图表（{restored} 张）至修改前样式。" };
        }

        RestoreSingleChart(chartObj, meta, snap);
        return new EngineActionResult { Success = true, Message = "已恢复当前图表至修改前样式。" };
    }

    private static ChartStyleSnapshot CaptureSingleChart(dynamic chartObj, InkCraftMetadata? meta)
    {
        var snap = new ChartStyleSnapshot();
        dynamic ch = chartObj.Chart;
        try { snap.ChartAreaBorderVisible = Convert.ToInt32(ch.ChartArea.Format.Line.Visible) != 0; } catch { /* ignore */ }
        try { snap.HasLegend = Convert.ToBoolean(ch.HasLegend); } catch { /* ignore */ }
        try { if (snap.HasLegend) snap.LegendPosition = Convert.ToInt32(ch.Legend.Position); } catch { /* ignore */ }
        try { snap.HasMajorGridlines = Convert.ToBoolean(ch.Axes(XlValue, XlPrimary).HasMajorGridlines); } catch { /* ignore */ }
        try { snap.ValueAxisNumberFormat = Convert.ToString(ch.Axes(XlValue, XlPrimary).TickLabels.NumberFormat); } catch { /* ignore */ }
        try
        {
            dynamic vAx = ch.Axes(XlValue, XlPrimary);
            try { snap.ValueAxisMinScale = Convert.ToDouble(vAx.MinimumScale); } catch { /* ignore */ }
            try { snap.ValueAxisMinIsAuto = Convert.ToBoolean(vAx.MinimumScaleIsAuto); } catch { /* ignore */ }
            try { snap.ValueAxisMaxScale = Convert.ToDouble(vAx.MaximumScale); } catch { /* ignore */ }
            try { snap.ValueAxisMaxIsAuto = Convert.ToBoolean(vAx.MaximumScaleIsAuto); } catch { /* ignore */ }
            try { snap.PrimaryValueAxisTickRgb = Convert.ToInt32(vAx.TickLabels.Font.Color); } catch { /* ignore */ }
            try { snap.PrimaryValueAxisLineRgb = Convert.ToInt32(vAx.Format.Line.ForeColor.RGB); } catch { /* ignore */ }
            try { if (Convert.ToBoolean(vAx.HasTitle)) snap.PrimaryValueAxisTitleRgb = Convert.ToInt32(vAx.AxisTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB); } catch { /* ignore */ }
        }
        catch { /* ignore */ }

        try
        {
            dynamic cAx = ch.Axes(XlCategory, XlPrimary);
            try { snap.CategoryReversePlotOrder = Convert.ToBoolean(cAx.ReversePlotOrder); } catch { /* ignore */ }
            try { snap.CategoryTickLabelPosition = Convert.ToInt32(cAx.TickLabelPosition); } catch { /* ignore */ }
        }
        catch { /* ignore */ }

        try
        {
            dynamic sAx = ch.Axes(XlValue, XlSecondary);
            try { snap.SecondaryValueAxisTickRgb = Convert.ToInt32(sAx.TickLabels.Font.Color); } catch { /* ignore */ }
            try { snap.SecondaryValueAxisLineRgb = Convert.ToInt32(sAx.Format.Line.ForeColor.RGB); } catch { /* ignore */ }
            try { if (Convert.ToBoolean(sAx.HasTitle)) snap.SecondaryValueAxisTitleRgb = Convert.ToInt32(sAx.AxisTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB); } catch { /* ignore */ }
        }
        catch { /* secondary axis optional */ }

        var protectedIndices = GetProtectedIndices(meta);
        var count = 0;
        try { count = Convert.ToInt32(ch.SeriesCollection().Count); } catch { /* ignore */ }
        for (var i = 1; i <= count; i++)
        {
            if (protectedIndices.Contains(i)) continue;
            dynamic s = ch.SeriesCollection(i);
            var ss = new SeriesStyleSnapshot { Index = i };
            try { ss.FillRgb = Convert.ToInt32(s.Format.Fill.ForeColor.RGB); } catch { /* ignore */ }
            try { ss.LineRgb = Convert.ToInt32(s.Format.Line.ForeColor.RGB); } catch { /* ignore */ }
            try
            {
                ss.HasDataLabels = Convert.ToBoolean(s.HasDataLabels);
                if (ss.HasDataLabels) ss.DataLabelNumberFormat = Convert.ToString(s.DataLabels.NumberFormat);
            }
            catch { /* ignore */ }
            try { ss.TrendlineCount = Convert.ToInt32(s.Trendlines().Count); } catch { /* ignore */ }
            try { ss.HasErrorBars = Convert.ToBoolean(s.HasErrorBars); } catch { /* ignore */ }
            snap.Series.Add(ss);
        }
        return snap;
    }

    private static void RestoreSingleChart(dynamic chartObj, InkCraftMetadata? meta, ChartStyleSnapshot snap)
    {
        dynamic ch = chartObj.Chart;
        try { ch.ChartArea.Format.Line.Visible = snap.ChartAreaBorderVisible ? -1 : 0; } catch { /* ignore */ }
        try
        {
            ch.HasLegend = snap.HasLegend;
            if (snap.HasLegend && snap.LegendPosition != 0) ch.Legend.Position = snap.LegendPosition;
        }
        catch { /* ignore */ }
        try { ch.Axes(XlValue, XlPrimary).HasMajorGridlines = snap.HasMajorGridlines; } catch { /* ignore */ }
        try
        {
            dynamic vAx = ch.Axes(XlValue, XlPrimary);
            if (!string.IsNullOrEmpty(snap.ValueAxisNumberFormat))
            {
                vAx.TickLabels.NumberFormat = snap.ValueAxisNumberFormat;
            }
            if (snap.ValueAxisMinScale.HasValue) try { vAx.MinimumScale = snap.ValueAxisMinScale.Value; } catch { /* ignore */ }
            if (snap.ValueAxisMinIsAuto.HasValue) try { vAx.MinimumScaleIsAuto = snap.ValueAxisMinIsAuto.Value; } catch { /* ignore */ }
            if (snap.ValueAxisMaxScale.HasValue) try { vAx.MaximumScale = snap.ValueAxisMaxScale.Value; } catch { /* ignore */ }
            if (snap.ValueAxisMaxIsAuto.HasValue) try { vAx.MaximumScaleIsAuto = snap.ValueAxisMaxIsAuto.Value; } catch { /* ignore */ }
            if (snap.PrimaryValueAxisTickRgb.HasValue) try { vAx.TickLabels.Font.Color = snap.PrimaryValueAxisTickRgb.Value; } catch { /* ignore */ }
            if (snap.PrimaryValueAxisLineRgb.HasValue) try { vAx.Format.Line.ForeColor.RGB = snap.PrimaryValueAxisLineRgb.Value; } catch { /* ignore */ }
            if (snap.PrimaryValueAxisTitleRgb.HasValue) try { if (Convert.ToBoolean(vAx.HasTitle)) vAx.AxisTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = snap.PrimaryValueAxisTitleRgb.Value; } catch { /* ignore */ }
        }
        catch { /* ignore */ }

        try
        {
            dynamic cAx = ch.Axes(XlCategory, XlPrimary);
            if (snap.CategoryReversePlotOrder.HasValue) try { cAx.ReversePlotOrder = snap.CategoryReversePlotOrder.Value; } catch { /* ignore */ }
            if (snap.CategoryTickLabelPosition.HasValue) try { cAx.TickLabelPosition = snap.CategoryTickLabelPosition.Value; } catch { /* ignore */ }
        }
        catch { /* ignore */ }

        if (snap.SecondaryValueAxisTickRgb.HasValue || snap.SecondaryValueAxisLineRgb.HasValue || snap.SecondaryValueAxisTitleRgb.HasValue)
        {
            try
            {
                dynamic sAx = ch.Axes(XlValue, XlSecondary);
                if (snap.SecondaryValueAxisTickRgb.HasValue) try { sAx.TickLabels.Font.Color = snap.SecondaryValueAxisTickRgb.Value; } catch { /* ignore */ }
                if (snap.SecondaryValueAxisLineRgb.HasValue) try { sAx.Format.Line.ForeColor.RGB = snap.SecondaryValueAxisLineRgb.Value; } catch { /* ignore */ }
                if (snap.SecondaryValueAxisTitleRgb.HasValue) try { if (Convert.ToBoolean(sAx.HasTitle)) sAx.AxisTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = snap.SecondaryValueAxisTitleRgb.Value; } catch { /* ignore */ }
            }
            catch { /* ignore */ }
        }

        var protectedIndices = GetProtectedIndices(meta);
        var count = 0;
        try { count = Convert.ToInt32(ch.SeriesCollection().Count); } catch { /* ignore */ }
        foreach (var ss in snap.Series)
        {
            if (ss.Index < 1 || ss.Index > count || protectedIndices.Contains(ss.Index)) continue;
            dynamic s = ch.SeriesCollection(ss.Index);
            try { if (ss.FillRgb.HasValue) s.Format.Fill.ForeColor.RGB = ss.FillRgb.Value; } catch { /* ignore */ }
            try { if (ss.LineRgb.HasValue) s.Format.Line.ForeColor.RGB = ss.LineRgb.Value; } catch { /* ignore */ }
            try
            {
                s.HasDataLabels = ss.HasDataLabels;
                if (ss.HasDataLabels && !string.IsNullOrEmpty(ss.DataLabelNumberFormat))
                {
                    s.DataLabels.NumberFormat = ss.DataLabelNumberFormat;
                }
            }
            catch { /* ignore */ }
            if (ss.TrendlineCount.HasValue)
            {
                try
                {
                    var curTl = Convert.ToInt32(s.Trendlines().Count);
                    for (var ti = curTl; ti > ss.TrendlineCount.Value; ti--)
                    {
                        s.Trendlines(ti).Delete();
                    }
                }
                catch { /* ignore */ }
            }
            if (ss.HasErrorBars.HasValue && !ss.HasErrorBars.Value)
            {
                try
                {
                    if (Convert.ToBoolean(s.HasErrorBars))
                    {
                        try { s.ErrorBars.Delete(); } catch { s.HasErrorBars = false; }
                    }
                }
                catch { /* ignore */ }
            }
        }
    }

    private static HashSet<int> GetProtectedIndices(InkCraftMetadata? meta)
    {
        var set = new HashSet<int>();
        if (meta == null) return set;
        foreach (var r in meta.SeriesRoles)
        {
            if (r.Role is "transparentSpacer" or "thresholdBand" or "referenceLine" or "labelHelper" or "outlier")
            {
                set.Add(r.Index);
            }
        }
        return set;
    }

    private static (string Key, InkCraftMetadata? Meta) BuildKeyForChart(object wbObj, object sheetObj, object chartObjRef)
    {
        dynamic wb = wbObj;
        dynamic sheet = sheetObj;
        var meta = ExtractMeta(chartObjRef);
        string wbId = string.Empty;
        try
        {
            string? full = Convert.ToString(wb.FullName);
            string? name = Convert.ToString(wb.Name);
            wbId = !string.IsNullOrWhiteSpace(full) ? full! : (!string.IsNullOrWhiteSpace(name) ? name! : "wb");
        }
        catch { wbId = "wb"; }
        string sheetId = string.Empty;
        try
        {
            string? codeName = Convert.ToString(sheet.CodeName);
            string? sheetName = Convert.ToString(sheet.Name);
            sheetId = !string.IsNullOrWhiteSpace(codeName) ? codeName! : (!string.IsNullOrWhiteSpace(sheetName) ? sheetName! : "sheet");
        }
        catch { sheetId = "sheet"; }
        string objId = !string.IsNullOrWhiteSpace(meta?.GroupId) ? meta!.GroupId! : (!string.IsNullOrWhiteSpace(meta?.Id) ? meta!.Id : SafeChartName(chartObjRef));
        string kind = meta?.ObjectModel ?? "Chart";
        return (StyleSnapshotStore.BuildKey(wbId, sheetId, objId, kind), meta);
    }

    private static InkCraftMetadata? ExtractMeta(object chartObjRef)
    {
        dynamic chartObj = chartObjRef;
        try
        {
            var alt = Convert.ToString(chartObj.ShapeRange.AlternativeText) ?? string.Empty;
            return MetadataEnvelope.TryExtract(alt);
        }
        catch { return null; }
    }

    private static string SafeChartName(object chartObjRef)
    {
        dynamic chartObj = chartObjRef;
        try { return Convert.ToString(chartObj.Name) ?? "Chart"; } catch { return "Chart"; }
    }

    private static List<object> FindGroupMembers(object sheetObj, string groupId)
    {
        dynamic sheet = sheetObj;
        var list = new List<object>();
        try
        {
            var count = Convert.ToInt32(sheet.ChartObjects().Count);
            for (var i = 1; i <= count; i++)
            {
                object co = sheet.ChartObjects(i);
                var m = ExtractMeta(co);
                if (m != null && string.Equals(m.GroupId, groupId, StringComparison.OrdinalIgnoreCase))
                {
                    list.Add(co);
                }
            }
        }
        catch { /* ignore */ }
        return list;
    }
}
