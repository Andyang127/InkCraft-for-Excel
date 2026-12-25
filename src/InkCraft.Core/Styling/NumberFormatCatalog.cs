using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using Newtonsoft.Json.Linq;

namespace InkCraft.Core.Styling;

public sealed class NumberFormatRule
{
    public string Key { get; set; } = string.Empty;
    public string Mode { get; set; } = string.Empty;
    public string? FormatCode { get; set; }
    public double? Divisor { get; set; }
    public string? UnitLabel { get; set; }
    public string Description { get; set; } = string.Empty;
}

public static class NumberFormatCatalog
{
    private static readonly Lazy<(double Threshold, Dictionary<string, NumberFormatRule> Rules)> Cache = new(Load);

    public static double AuditThresholdMinAbsMax => Cache.Value.Threshold;

    public static NumberFormatRule? GetFormat(string key)
    {
        if (string.IsNullOrWhiteSpace(key)) return null;
        return Cache.Value.Rules.TryGetValue(key.Trim(), out var rule) ? rule : null;
    }

    private static (double, Dictionary<string, NumberFormatRule>) Load()
    {
        var rules = new Dictionary<string, NumberFormatRule>(StringComparer.OrdinalIgnoreCase);
        double threshold = 10000;

        try
        {
            var asm = Assembly.GetExecutingAssembly();
            using var stream = asm.GetManifestResourceStream("InkCraft.Core.Resources.number-formats.json");
            if (stream != null)
            {
                using var reader = new StreamReader(stream);
                var jo = JObject.Parse(reader.ReadToEnd());
                threshold = jo["auditThresholdMinAbsMax"]?.Value<double>() ?? 10000;
                if (jo["formats"] is JObject formats)
                {
                    foreach (var prop in formats.Properties())
                    {
                        var v = (JObject)prop.Value;
                        rules[prop.Name] = new NumberFormatRule
                        {
                            Key = prop.Name,
                            Mode = v["mode"]?.ToString() ?? string.Empty,
                            FormatCode = v["formatCode"]?.Type == JTokenType.Null ? null : v["formatCode"]?.ToString(),
                            Divisor = v["divisor"]?.Value<double>(),
                            UnitLabel = v["unitLabel"]?.ToString(),
                            Description = v["description"]?.ToString() ?? string.Empty
                        };
                    }
                }
            }
        }
        catch { /* fallback below */ }

        if (rules.Count == 0)
        {
            rules["K"] = new NumberFormatRule { Key = "K", Mode = "customNumberFormat", FormatCode = "0.0,\"K\"" };
            rules["M"] = new NumberFormatRule { Key = "M", Mode = "customNumberFormat", FormatCode = "0.0,,\"M\"" };
            rules["wan"] = new NumberFormatRule { Key = "wan", Mode = "scaledHelperColumn", Divisor = 10000, UnitLabel = "万", FormatCode = null };
        }

        return (threshold, rules);
    }
}
