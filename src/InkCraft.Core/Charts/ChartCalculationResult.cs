using System.Collections.Generic;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class ChartWarning
{
    public string Code { get; set; } = string.Empty;
    public string Message { get; set; } = string.Empty;
}

public sealed class ChartCalculationResult<T>
{
    public bool Success { get; }
    public T? Value { get; }
    public string? ErrorCode { get; }
    public string? ErrorMessage { get; }
    public List<ChartWarning> Warnings { get; } = new();
    public List<SeriesRoleEntry> SeriesRoles { get; } = new();

    private ChartCalculationResult(bool success, T? value, string? errorCode, string? errorMessage)
    {
        Success = success;
        Value = value;
        ErrorCode = errorCode;
        ErrorMessage = errorMessage;
    }

    public static ChartCalculationResult<T> Ok(
        T value,
        IEnumerable<SeriesRoleEntry>? seriesRoles = null,
        IEnumerable<ChartWarning>? warnings = null)
    {
        var r = new ChartCalculationResult<T>(true, value, null, null);
        if (seriesRoles != null) r.SeriesRoles.AddRange(seriesRoles);
        if (warnings != null) r.Warnings.AddRange(warnings);
        return r;
    }

    public static ChartCalculationResult<T> Fail(string errorCode, string message) =>
        new(false, default, errorCode, message);
}
