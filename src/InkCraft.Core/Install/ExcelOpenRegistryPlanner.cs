using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;

namespace InkCraft.Core.Install;

public sealed class OpenRegistryPlan
{
    public bool MatchedAny { get; set; }
    public Dictionary<string, string> ValuesToSet { get; } = new(StringComparer.OrdinalIgnoreCase);
    public List<string> KeysToDelete { get; } = new();
    public Dictionary<string, string> RollbackValuesToRestore { get; } = new(StringComparer.OrdinalIgnoreCase);
    public List<string> RollbackKeysToDelete { get; } = new();
}

public static class ExcelOpenRegistryPlanner
{
    private static readonly Regex OpenKeyRegex = new("^OPEN([1-9][0-9]*)?$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private static readonly Regex SwitchPrefixRegex = new(@"^(?:/[A-Za-z]+\s+)+", RegexOptions.Compiled);

    public static string FormatOpenKey(int index) => index == 0 ? "OPEN" : "OPEN" + index;

    public static bool TryParseOpenKeyIndex(string keyName, out int index)
    {
        index = -1;
        if (string.IsNullOrEmpty(keyName))
        {
            return false;
        }

        var match = OpenKeyRegex.Match(keyName);
        if (!match.Success)
        {
            return false;
        }

        if (!match.Groups[1].Success)
        {
            index = 0;
            return true;
        }

        return int.TryParse(match.Groups[1].Value, out index);
    }

    public static string? TryExtractNormalizedPath(string rawValue)
    {
        if (string.IsNullOrWhiteSpace(rawValue))
        {
            return null;
        }

        var trimmed = SwitchPrefixRegex.Replace(rawValue.Trim(), string.Empty).Trim();
        if (trimmed.Length >= 2 && trimmed[0] == '"' && trimmed[trimmed.Length - 1] == '"')
        {
            trimmed = trimmed.Substring(1, trimmed.Length - 2).Trim();
        }
        else if (trimmed.StartsWith("\"", StringComparison.Ordinal))
        {
            var endQuote = trimmed.IndexOf('"', 1);
            if (endQuote > 1)
            {
                trimmed = trimmed.Substring(1, endQuote - 1).Trim();
            }
        }

        if (string.IsNullOrWhiteSpace(trimmed))
        {
            return null;
        }

        try
        {
            if (!Path.IsPathRooted(trimmed))
            {
                return null;
            }
            return Path.GetFullPath(trimmed).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }
        catch
        {
            return null;
        }
    }

    private static string NormalizeTargetPath(string targetXllPath)
    {
        if (string.IsNullOrWhiteSpace(targetXllPath))
        {
            throw new ArgumentException("Target XLL path must not be empty.", nameof(targetXllPath));
        }

        return Path.GetFullPath(targetXllPath.Trim().Trim('"'))
            .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
    }

    private static List<KeyValuePair<int, KeyValuePair<string, string>>> ParseSortedOpenEntries(
        IDictionary<string, string> existingEntries)
    {
        var parsed = new List<KeyValuePair<int, KeyValuePair<string, string>>>();
        foreach (var kvp in existingEntries)
        {
            if (TryParseOpenKeyIndex(kvp.Key, out var idx))
            {
                parsed.Add(new KeyValuePair<int, KeyValuePair<string, string>>(idx, kvp));
            }
        }
        return parsed.OrderBy(p => p.Key).ToList();
    }

    public static OpenRegistryPlan PlanRegister(IDictionary<string, string> existingEntries, string targetXllPath)
    {
        var normalizedTarget = NormalizeTargetPath(targetXllPath);
        var formattedValue = $"\"{normalizedTarget}\"";
        var plan = new OpenRegistryPlan();

        var sorted = ParseSortedOpenEntries(existingEntries);
        foreach (var entry in sorted)
        {
            var extracted = TryExtractNormalizedPath(entry.Value.Value);
            if (extracted != null && string.Equals(extracted, normalizedTarget, StringComparison.OrdinalIgnoreCase))
            {
                plan.MatchedAny = true;
                var key = FormatOpenKey(entry.Key);
                plan.ValuesToSet[key] = formattedValue;
                plan.RollbackValuesToRestore[key] = entry.Value.Value;
                return plan;
            }
        }

        var usedIndices = new HashSet<int>(sorted.Select(e => e.Key));
        var nextIndex = 0;
        while (usedIndices.Contains(nextIndex))
        {
            nextIndex++;
        }

        var newKey = FormatOpenKey(nextIndex);
        plan.ValuesToSet[newKey] = formattedValue;
        plan.RollbackKeysToDelete.Add(newKey);
        return plan;
    }

    public static OpenRegistryPlan PlanUnregister(IDictionary<string, string> existingEntries, string targetXllPath)
    {
        var normalizedTarget = NormalizeTargetPath(targetXllPath);
        var plan = new OpenRegistryPlan();

        var sorted = ParseSortedOpenEntries(existingEntries);
        var remaining = new List<string>();

        foreach (var entry in sorted)
        {
            var extracted = TryExtractNormalizedPath(entry.Value.Value);
            if (extracted != null && string.Equals(extracted, normalizedTarget, StringComparison.OrdinalIgnoreCase))
            {
                plan.MatchedAny = true;
            }
            else
            {
                remaining.Add(entry.Value.Value);
            }
        }

        if (!plan.MatchedAny)
        {
            return plan;
        }

        var existingByCanonicalKey = sorted.ToDictionary(
            e => FormatOpenKey(e.Key),
            e => e.Value.Value,
            StringComparer.OrdinalIgnoreCase);

        var newByKey = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < remaining.Count; i++)
        {
            newByKey[FormatOpenKey(i)] = remaining[i];
        }

        foreach (var kvp in newByKey)
        {
            if (!existingByCanonicalKey.TryGetValue(kvp.Key, out var oldVal) ||
                !string.Equals(oldVal, kvp.Value, StringComparison.Ordinal))
            {
                plan.ValuesToSet[kvp.Key] = kvp.Value;
                if (existingByCanonicalKey.TryGetValue(kvp.Key, out var restoreVal))
                {
                    plan.RollbackValuesToRestore[kvp.Key] = restoreVal;
                }
                else
                {
                    plan.RollbackKeysToDelete.Add(kvp.Key);
                }
            }
        }

        foreach (var kvp in existingByCanonicalKey)
        {
            if (!newByKey.ContainsKey(kvp.Key))
            {
                plan.KeysToDelete.Add(kvp.Key);
                plan.RollbackValuesToRestore[kvp.Key] = kvp.Value;
            }
        }

        return plan;
    }
}
