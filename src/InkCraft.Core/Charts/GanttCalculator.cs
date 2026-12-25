using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public sealed class GanttTaskInput
{
    public string Name { get; set; } = string.Empty;
    public double StartSerial { get; set; }
    public double? DurationDays { get; set; }
    public double? EndSerial { get; set; }
}

public sealed class GanttTaskRow
{
    public string Name { get; set; } = string.Empty;
    public double StartSerial { get; set; }
    public double OffsetFromMin { get; set; }
    public double DurationDays { get; set; }
    public double EndSerialExclusive { get; set; }
}

public sealed class GanttPlan
{
    public double MinStartSerial { get; set; }
    public double MaxEndSerial { get; set; }
    public List<GanttTaskRow> Tasks { get; } = new();
}

public static class GanttCalculator
{
    public static ChartCalculationResult<GanttPlan> Calculate(IReadOnlyList<GanttTaskInput>? tasks)
    {
        if (tasks == null || tasks.Count == 0)
        {
            return ChartCalculationResult<GanttPlan>.Fail(
                ErrorCodes.InsufficientSampleOrStat,
                "甘特图至少需要 1 项有效任务数据。");
        }

        double minStart = double.PositiveInfinity;
        double maxEnd = double.NegativeInfinity;
        var parsed = new List<(string Name, double Start, double Duration, double EndExcl)>();

        for (var i = 0; i < tasks.Count; i++)
        {
            var t = tasks[i];
            if (double.IsNaN(t.StartSerial) || double.IsInfinity(t.StartSerial))
            {
                return ChartCalculationResult<GanttPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"甘特图第 {i + 1} 项开始日期无效。");
            }

            double duration;
            if (t.DurationDays.HasValue)
            {
                duration = t.DurationDays.Value;
                if (double.IsNaN(duration) || double.IsInfinity(duration) || duration <= 0.0)
                {
                    return ChartCalculationResult<GanttPlan>.Fail(
                        ErrorCodes.InvalidNumericOrDomainValue,
                        $"甘特图第 {i + 1} 项持续天数必须大于 0（当前值：{duration}）。");
                }
            }
            else if (t.EndSerial.HasValue)
            {
                var end = t.EndSerial.Value;
                if (double.IsNaN(end) || double.IsInfinity(end) || end < t.StartSerial)
                {
                    return ChartCalculationResult<GanttPlan>.Fail(
                        ErrorCodes.InvalidNumericOrDomainValue,
                        $"甘特图第 {i + 1} 项结束日期早于开始日期。");
                }
                // Spec §5.3 #1: inclusive end date -> duration = end - start + 1
                duration = end - t.StartSerial + 1.0;
            }
            else
            {
                return ChartCalculationResult<GanttPlan>.Fail(
                    ErrorCodes.InvalidNumericOrDomainValue,
                    $"甘特图第 {i + 1} 项缺少持续天数或结束日期。");
            }

            var endExcl = t.StartSerial + duration;
            if (t.StartSerial < minStart) minStart = t.StartSerial;
            if (endExcl > maxEnd) maxEnd = endExcl;
            var name = string.IsNullOrWhiteSpace(t.Name) ? $"任务{i + 1}" : t.Name.Trim();
            parsed.Add((name, t.StartSerial, duration, endExcl));
        }

        var plan = new GanttPlan
        {
            MinStartSerial = minStart,
            MaxEndSerial = maxEnd
        };

        foreach (var p in parsed)
        {
            plan.Tasks.Add(new GanttTaskRow
            {
                Name = p.Name,
                StartSerial = p.Start,
                OffsetFromMin = p.Start - minStart,
                DurationDays = p.Duration,
                EndSerialExclusive = p.EndExcl
            });
        }

        var roles = new[]
        {
            new SeriesRoleEntry { Index = 1, Role = "transparentSpacer" },
            new SeriesRoleEntry { Index = 2, Role = "primary" }
        };

        return ChartCalculationResult<GanttPlan>.Ok(plan, roles);
    }
}
