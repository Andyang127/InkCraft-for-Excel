using System;
using System.Collections.Generic;
using System.Linq;

namespace InkCraft.Core.Styling;

public sealed class SeriesStyleSnapshot
{
    public int Index { get; set; }
    public int? FillRgb { get; set; }
    public int? LineRgb { get; set; }
    public bool HasDataLabels { get; set; }
    public string? DataLabelNumberFormat { get; set; }
    public int? TrendlineCount { get; set; }
    public bool? HasErrorBars { get; set; }
}

public sealed class ChartStyleSnapshot
{
    public bool ChartAreaBorderVisible { get; set; }
    public bool HasLegend { get; set; }
    public int LegendPosition { get; set; }
    public bool HasMajorGridlines { get; set; }
    public string? ValueAxisNumberFormat { get; set; }
    public double? ValueAxisMinScale { get; set; }
    public bool? ValueAxisMinIsAuto { get; set; }
    public double? ValueAxisMaxScale { get; set; }
    public bool? ValueAxisMaxIsAuto { get; set; }
    public bool? CategoryReversePlotOrder { get; set; }
    public int? CategoryTickLabelPosition { get; set; }
    public int? PrimaryValueAxisLineRgb { get; set; }
    public int? PrimaryValueAxisTickRgb { get; set; }
    public int? PrimaryValueAxisTitleRgb { get; set; }
    public int? SecondaryValueAxisLineRgb { get; set; }
    public int? SecondaryValueAxisTickRgb { get; set; }
    public int? SecondaryValueAxisTitleRgb { get; set; }
    public List<SeriesStyleSnapshot> Series { get; } = new();
    public Dictionary<string, ChartStyleSnapshot> GroupMembers { get; } = new(StringComparer.OrdinalIgnoreCase);
}

public sealed class StyleSnapshotStore
{
    private int _capacity;
    private readonly Dictionary<string, LinkedListNode<(string Key, string WorkbookId, ChartStyleSnapshot Snapshot)>> _map =
        new(StringComparer.OrdinalIgnoreCase);
    private readonly LinkedList<(string Key, string WorkbookId, ChartStyleSnapshot Snapshot)> _lru = new();

    public StyleSnapshotStore(int capacity = 20)
    {
        _capacity = Math.Max(1, capacity);
    }

    public int Capacity => _capacity;

    public int Count => _map.Count;

    public void SetCapacity(int capacity)
    {
        _capacity = Math.Max(1, capacity);
        while (_map.Count > _capacity && _lru.Last != null)
        {
            var oldest = _lru.Last;
            _lru.RemoveLast();
            _map.Remove(oldest.Value.Key);
        }
    }

    public static string BuildKey(string workbookId, string sheetId, string objectOrGroupId, string objectKind) =>
        $"{workbookId ?? string.Empty}|{sheetId ?? string.Empty}|{objectOrGroupId ?? string.Empty}|{objectKind ?? "Chart"}";

    public void Put(string key, ChartStyleSnapshot snapshot)
    {
        var wbId = ExtractWorkbookId(key);
        if (_map.TryGetValue(key, out var existing))
        {
            _lru.Remove(existing);
            existing.Value = (key, wbId, snapshot);
            _lru.AddFirst(existing);
            return;
        }

        if (_map.Count >= _capacity && _lru.Last != null)
        {
            var oldest = _lru.Last;
            _lru.RemoveLast();
            _map.Remove(oldest.Value.Key);
        }

        var node = _lru.AddFirst((key, wbId, snapshot));
        _map[key] = node;
    }

    public bool TryGet(string key, out ChartStyleSnapshot? snapshot)
    {
        if (_map.TryGetValue(key, out var node))
        {
            _lru.Remove(node);
            _lru.AddFirst(node);
            snapshot = node.Value.Snapshot;
            return true;
        }
        snapshot = null;
        return false;
    }

    public void Clear()
    {
        _lru.Clear();
        _map.Clear();
    }

    public void RemoveByWorkbook(string workbookId)
    {
        var toRemove = _map.Values
            .Where(n => string.Equals(n.Value.WorkbookId, workbookId, StringComparison.OrdinalIgnoreCase))
            .ToList();
        foreach (var node in toRemove)
        {
            _lru.Remove(node);
            _map.Remove(node.Value.Key);
        }
    }

    private static string ExtractWorkbookId(string key)
    {
        var idx = key.IndexOf('|');
        return idx >= 0 ? key.Substring(0, idx) : key;
    }
}
