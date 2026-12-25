using System;
using System.Collections.Generic;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;

namespace InkCraft.Core.Charts;

public enum RoseScalingMode
{
    Area,
    Radius
}

public sealed class RoseItemInput
{
    public string Name { get; set; } = string.Empty;
    public double Value { get; set; }
}

public sealed class RoseOptions
{
    public RoseScalingMode Scaling { get; set; } = RoseScalingMode.Area;
    public int TotalVertices { get; set; } = 360;
}

public sealed class RoseSectorPlan
{
    public string Name { get; set; } = string.Empty;
    public double Value { get; set; }
    public double Radius { get; set; }
}

public sealed class RoseVertex
{
    public int Index { get; set; }
    public string Label { get; set; } = string.Empty;
    public int SectorIndex { get; set; }
    public double Radius { get; set; }
    public bool IsSectorDivider { get; set; }
}

public sealed class RosePlan
{
    public RoseScalingMode Scaling { get; set; }
    public List<RoseSectorPlan> Sectors { get; } = new();
    public List<RoseVertex> Vertices { get; } = new();
}

public static class RoseCalculator
{
    public static ChartCalculationResult<RosePlan> Calculate(
        IReadOnlyList<RoseItemInput> items,
        RoseOptions? options = null)
    {
        options ??= new RoseOptions();
        if (items == null || items.Count < 2)
        {
            return ChartCalculationResult<RosePlan>.Fail(ErrorCodes.InsufficientSampleOrStat, "南丁格尔玫瑰图至少需要 2 个分类。");
        }

        double total = 0.0;
        foreach (var item in items)
        {
            if (double.IsNaN(item.Value) || double.IsInfinity(item.Value) || item.Value < 0.0)
            {
                return ChartCalculationResult<RosePlan>.Fail(ErrorCodes.InvalidNumericOrDomainValue, $"分类「{item.Name}」数值必须为非负有限数。");
            }
            total += item.Value;
        }

        if (total <= 0.0)
        {
            return ChartCalculationResult<RosePlan>.Fail(ErrorCodes.InsufficientSampleOrStat, "南丁格尔玫瑰图数值总和必须大于 0。");
        }

        var totalVertices = Math.Max(items.Count * 6, options.TotalVertices);
        var basePerSector = totalVertices / items.Count;
        var extra = totalVertices % items.Count;

        var plan = new RosePlan { Scaling = options.Scaling };
        var roles = new List<SeriesRoleEntry>();
        var vertexIdx = 0;

        for (var s = 0; s < items.Count; s++)
        {
            var radius = options.Scaling == RoseScalingMode.Area
                ? Math.Sqrt(items[s].Value)
                : items[s].Value;

            plan.Sectors.Add(new RoseSectorPlan
            {
                Name = items[s].Name,
                Value = items[s].Value,
                Radius = radius
            });
            roles.Add(new SeriesRoleEntry { Index = s + 1, Role = "primary" });

            var countForSector = basePerSector + (s < extra ? 1 : 0);
            var mid = (countForSector - 1) / 2;
            for (var k = 0; k < countForSector; k++)
            {
                var isDivider = k == countForSector - 1;
                plan.Vertices.Add(new RoseVertex
                {
                    Index = vertexIdx++,
                    Label = k == mid ? items[s].Name : string.Empty,
                    SectorIndex = s,
                    Radius = isDivider ? 0.0 : radius,
                    IsSectorDivider = isDivider
                });
            }
        }

        return ChartCalculationResult<RosePlan>.Ok(plan, roles);
    }
}
