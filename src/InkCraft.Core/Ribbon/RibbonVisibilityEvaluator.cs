using System;
using System.Collections.Generic;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Ribbon;

public sealed class RibbonVisibilityEvaluator
{
    private static readonly Dictionary<string, int> MilestoneOrder = new(StringComparer.OrdinalIgnoreCase)
    {
        ["POC1"] = 0,
        ["M1"] = 1,
        ["M2"] = 2,
        ["M3"] = 3
    };

    private readonly int _activeRank;
    private readonly HashSet<string> _excludedIds;
    private readonly Dictionary<string, int> _controlRanks;

    private RibbonVisibilityEvaluator(
        int activeRank,
        HashSet<string> excludedIds,
        Dictionary<string, int> controlRanks)
    {
        _activeRank = activeRank;
        _excludedIds = excludedIds;
        _controlRanks = controlRanks;
    }

    public static RibbonVisibilityEvaluator FromJson(string json)
    {
        var root = JObject.Parse(json);
        var activeName = (string?)root["activeMilestone"] ?? "M1";
        var activeRank = ResolveRank(activeName);

        var excluded = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (root["excludedControlIds"] is JArray excArr)
        {
            foreach (var item in excArr)
            {
                var id = item.Value<string>();
                if (!string.IsNullOrWhiteSpace(id)) excluded.Add(id!);
            }
        }

        var ranks = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        void IndexEntry(JToken entry, int inheritedRank)
        {
            var id = (string?)entry["id"];
            var ownMilestone = (string?)entry["milestone"];
            var rank = string.IsNullOrWhiteSpace(ownMilestone) ? inheritedRank : ResolveRank(ownMilestone!);
            if (!string.IsNullOrWhiteSpace(id))
            {
                ranks[id!] = rank;
            }
            if (entry["controls"] is JArray ctrls)
            {
                foreach (var c in ctrls) IndexEntry(c, rank);
            }
            if (entry["items"] is JArray items)
            {
                foreach (var it in items) IndexEntry(it, rank);
            }
        }

        if (root["groups"] is JArray groups)
        {
            foreach (var g in groups) IndexEntry(g, 1);
        }
        if (root["pocControls"] is JArray pocCtrls)
        {
            foreach (var p in pocCtrls) IndexEntry(p, 0);
        }

        return new RibbonVisibilityEvaluator(activeRank, excluded, ranks);
    }

    public bool IsVisible(string? controlId)
    {
        if (string.IsNullOrWhiteSpace(controlId))
        {
            return true;
        }

        if (_excludedIds.Contains(controlId!))
        {
            return false;
        }

        if (_controlRanks.TryGetValue(controlId!, out var requiredRank))
        {
            return requiredRank <= _activeRank;
        }

        return true;
    }

    private static int ResolveRank(string milestone) =>
        MilestoneOrder.TryGetValue(milestone.Trim(), out var rank) ? rank : int.MaxValue;
}
