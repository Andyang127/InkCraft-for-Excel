using System;

namespace InkCraft.Excel.Engine;

public sealed class ListObjectBinding
{
    public string TableName { get; set; } = string.Empty;
    public string RangeAddress { get; set; } = string.Empty;
    public int StartRow { get; set; }
    public int StartCol { get; set; }
    public int Rows { get; set; }
    public int Cols { get; set; }
}

public static class ExcelListObjectResolver
{
    public static ListObjectBinding? TryResolve(object sheetObj, int row, int col)
    {
        dynamic sheet = sheetObj;
        try
        {
            var count = Convert.ToInt32(sheet.ListObjects.Count);
            for (var i = 1; i <= count; i++)
            {
                dynamic lo = sheet.ListObjects[i];
                dynamic rng = lo.Range;
                var r1 = Convert.ToInt32(rng.Row);
                var c1 = Convert.ToInt32(rng.Column);
                var rows = Convert.ToInt32(rng.Rows.Count);
                var cols = Convert.ToInt32(rng.Columns.Count);
                if (row >= r1 && row <= r1 + rows - 1 && col >= c1 && col <= c1 + cols - 1)
                {
                    return new ListObjectBinding
                    {
                        TableName = Convert.ToString(lo.Name) ?? string.Empty,
                        RangeAddress = Convert.ToString(rng.Address) ?? string.Empty,
                        StartRow = r1,
                        StartCol = c1,
                        Rows = rows,
                        Cols = cols
                    };
                }
            }
        }
        catch { /* ignore if ListObjects unsupported */ }

        return null;
    }
}
