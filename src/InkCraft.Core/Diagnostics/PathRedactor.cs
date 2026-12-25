using System;
using System.Text.RegularExpressions;

namespace InkCraft.Core.Diagnostics;

public static class PathRedactor
{
    public static string Redact(string input, string? userProfile = null, string? localAppData = null)
    {
        if (string.IsNullOrEmpty(input))
        {
            return input ?? string.Empty;
        }

        var local = string.IsNullOrEmpty(localAppData)
            ? Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData)
            : localAppData!;
        var profile = string.IsNullOrEmpty(userProfile)
            ? Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)
            : userProfile!;

        var output = input;
        if (!string.IsNullOrEmpty(local))
        {
            output = ReplaceIgnoreCase(output, local.TrimEnd('\\', '/'), "<LOCALAPPDATA>");
        }
        if (!string.IsNullOrEmpty(profile))
        {
            output = ReplaceIgnoreCase(output, profile.TrimEnd('\\', '/'), "<USERPROFILE>");
        }
        return output;
    }

    private static string ReplaceIgnoreCase(string source, string oldValue, string newValue)
    {
        return Regex.Replace(source, Regex.Escape(oldValue), _ => newValue, RegexOptions.IgnoreCase);
    }
}
