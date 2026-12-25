using System;

namespace InkCraft.Core.Formula;

public static class SheetNameEscaper
{
    public static string EscapeSheetName(string sheetName)
    {
        if (string.IsNullOrEmpty(sheetName))
        {
            throw new ArgumentException("Sheet name must not be empty.", nameof(sheetName));
        }

        return "'" + sheetName.Replace("'", "''") + "'";
    }

    public static string BuildRangeRef(string sheetName, string a1Range)
    {
        if (string.IsNullOrWhiteSpace(a1Range))
        {
            throw new ArgumentException("Range address must not be empty.", nameof(a1Range));
        }

        return $"{EscapeSheetName(sheetName)}!{a1Range.Trim()}";
    }
}
