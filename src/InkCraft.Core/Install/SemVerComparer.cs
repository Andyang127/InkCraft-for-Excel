using System;
using System.Text.RegularExpressions;

namespace InkCraft.Core.Install;

public static class SemVerComparer
{
    private static readonly Regex SemVerRegex = new(
        @"^v?(?<maj>\d+)\.(?<min>\d+)\.(?<pat>\d+)(?:-(?<pre>[0-9A-Za-z.-]+))?(?:\+[0-9A-Za-z.-]+)?$",
        RegexOptions.Compiled | RegexOptions.IgnoreCase);

    public static int Compare(string? left, string? right)
    {
        var l = Parse(left);
        var r = Parse(right);

        var c = l.Major.CompareTo(r.Major);
        if (c != 0) return c;
        c = l.Minor.CompareTo(r.Minor);
        if (c != 0) return c;
        c = l.Patch.CompareTo(r.Patch);
        if (c != 0) return c;

        var lHasPre = !string.IsNullOrEmpty(l.Prerelease);
        var rHasPre = !string.IsNullOrEmpty(r.Prerelease);
        if (!lHasPre && !rHasPre) return 0;
        if (!lHasPre && rHasPre) return 1;  // release > prerelease
        if (lHasPre && !rHasPre) return -1; // prerelease < release

        var lParts = l.Prerelease.Split('.');
        var rParts = r.Prerelease.Split('.');
        var count = Math.Min(lParts.Length, rParts.Length);
        for (var i = 0; i < count; i++)
        {
            c = CompareIdentifier(lParts[i], rParts[i]);
            if (c != 0) return c;
        }
        return lParts.Length.CompareTo(rParts.Length);
    }

    private static int CompareIdentifier(string a, string b)
    {
        if (int.TryParse(a, out var na) && int.TryParse(b, out var nb))
        {
            return na.CompareTo(nb);
        }
        return string.Compare(a, b, StringComparison.OrdinalIgnoreCase);
    }

    private static (int Major, int Minor, int Patch, string Prerelease) Parse(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return (0, 0, 0, string.Empty);
        }
        var m = SemVerRegex.Match(raw!.Trim());
        if (!m.Success)
        {
            return (0, 0, 0, raw.Trim());
        }
        return (
            int.Parse(m.Groups["maj"].Value),
            int.Parse(m.Groups["min"].Value),
            int.Parse(m.Groups["pat"].Value),
            m.Groups["pre"].Value);
    }
}
