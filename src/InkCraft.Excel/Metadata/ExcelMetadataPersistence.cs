using System;
using System.Collections.Generic;
using System.Security;
using System.Text.RegularExpressions;
using InkCraft.Core.Host;
using InkCraft.Core.Metadata;
using Newtonsoft.Json;

namespace InkCraft.Excel.Metadata;

/// <summary>
/// §7.3 3-tier resilient metadata persistence for Excel:
/// 1) Primary: ChartObject.ShapeRange.AlternativeText (append-only, preserves user alt text)
/// 2) Fallback 1: Workbook.CustomXMLParts (namespace urn:inkcraft:metadata:v1, bypasses 255-char COM limit)
/// 3) Fallback 2: Chunked hidden workbook Names (_InkCraft_Meta_&lt;id&gt;_0..N, &lt;=200 chars/chunk)
/// </summary>
public static class ExcelMetadataPersistence
{
    public const string CustomXmlNamespace = "urn:inkcraft:metadata:v1";

    public static void WriteMetadata(dynamic? wb, dynamic chartObject, InkCraftMetadata meta)
    {
        // Tier 1: ShapeRange.AlternativeText
        try
        {
            var existingAlt = string.Empty;
            try { existingAlt = Convert.ToString(chartObject.ShapeRange.AlternativeText) ?? string.Empty; } catch { /* ignore */ }
            var updated = MetadataEnvelope.AppendOrReplace(existingAlt, meta);
            chartObject.ShapeRange.AlternativeText = updated;
            var verify = Convert.ToString(chartObject.ShapeRange.AlternativeText) ?? string.Empty;
            if (MetadataEnvelope.TryExtract(verify) != null)
            {
                return;
            }
        }
        catch
        {
            // Fall through to Tier 2
        }

        // Resolve workbook if caller omitted it
        wb ??= TryResolveWorkbook(chartObject);
        if (wb is null) return;

        var chartName = SafeChartName(chartObject);
        var json = JsonConvert.SerializeObject(meta, Formatting.None);

        // Tier 2: Workbook.CustomXMLParts (no 255-char limit)
        try
        {
            RemoveExistingCustomXmlPart(wb, meta.Id, chartName);
            var safeId = SecurityElement.Escape(meta.Id) ?? meta.Id;
            var safeName = SecurityElement.Escape(chartName) ?? chartName;
            var safeJson = json.Replace("]]>", "]]]]><![CDATA[>");
            var xml = $"<InkCraftMeta xmlns=\"{CustomXmlNamespace}\" id=\"{safeId}\" chartName=\"{safeName}\"><![CDATA[{safeJson}]]></InkCraftMeta>";
            wb.CustomXMLParts.Add(xml);
            if (!meta.DegradedFlags.Contains($"{ErrorCodes.MetadataIoFailed}:customXmlFallback"))
            {
                meta.DegradedFlags.Add($"{ErrorCodes.MetadataIoFailed}:customXmlFallback");
            }
            return;
        }
        catch
        {
            // Fall through to Tier 3
        }

        // Tier 3: Chunked hidden defined names (<=200 chars/chunk)
        try
        {
            var key = SanitizeNameKey(string.IsNullOrWhiteSpace(meta.Id) ? chartName : meta.Id);
            var chunks = MetadataChunker.Chunk(key, json, maxChunkLen: 180);
            foreach (var kv in chunks)
            {
                try { wb.Names.Item(kv.Key).Delete(); } catch { /* ignore */ }
                var escaped = kv.Value.Replace("\"", "\"\"");
                wb.Names.Add(Name: kv.Key, RefersTo: $"=\"{escaped}\"", Visible: false);
            }
            if (!meta.DegradedFlags.Contains($"{ErrorCodes.MetadataIoFailed}:chunkedNamesFallback"))
            {
                meta.DegradedFlags.Add($"{ErrorCodes.MetadataIoFailed}:chunkedNamesFallback");
            }
        }
        catch
        {
            // Final best-effort: never crash chart creation
        }
    }

    public static InkCraftMetadata? TryReadMetadata(dynamic? wb, dynamic chartObject)
    {
        // Tier 1: ShapeRange.AlternativeText
        try
        {
            string alt = Convert.ToString(chartObject.ShapeRange.AlternativeText) ?? string.Empty;
            var direct = MetadataEnvelope.TryExtract(alt);
            if (direct != null) return direct;
        }
        catch { /* ignore */ }

        wb ??= TryResolveWorkbook(chartObject);
        if (wb is null) return null;

        var chartName = SafeChartName(chartObject);

        // Tier 2: Workbook.CustomXMLParts
        try
        {
            var count = Convert.ToInt32(wb.CustomXMLParts.Count);
            for (var i = 1; i <= count; i++)
            {
                dynamic part = wb.CustomXMLParts.Item(i);
                string xml = Convert.ToString(part.XML) ?? string.Empty;
                if (!xml.Contains(CustomXmlNamespace)) continue;
                if (!string.IsNullOrEmpty(chartName) && xml.Contains($"chartName=\"{SecurityElement.Escape(chartName)}\""))
                {
                    var m = Regex.Match(xml, @"<!\[CDATA\[(.*?)\]\]>", RegexOptions.Singleline);
                    if (m.Success)
                    {
                        var rawJson = m.Groups[1].Value.Replace("]]]]><![CDATA[>", "]]>");
                        var parsed = JsonConvert.DeserializeObject<InkCraftMetadata>(rawJson);
                        if (parsed != null) return parsed;
                    }
                }
            }
        }
        catch { /* ignore */ }

        // Tier 3: Chunked hidden defined names
        try
        {
            var key = SanitizeNameKey(chartName);
            var prefix = $"_InkCraft_Meta_{key}_";
            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var count = Convert.ToInt32(wb.Names.Count);
            for (var i = 1; i <= count; i++)
            {
                dynamic nm = wb.Names.Item(i);
                string n = Convert.ToString(nm.Name) ?? string.Empty;
                if (!n.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
                string refers = Convert.ToString(nm.RefersTo) ?? string.Empty;
                if (refers.StartsWith("=\"") && refers.EndsWith("\"") && refers.Length >= 3)
                {
                    refers = refers.Substring(2, refers.Length - 3).Replace("\"\"", "\"");
                }
                map[n] = refers;
            }
            if (map.Count > 0)
            {
                var reassembled = MetadataChunker.Reassemble(map, key);
                if (!string.IsNullOrWhiteSpace(reassembled))
                {
                    return JsonConvert.DeserializeObject<InkCraftMetadata>(reassembled);
                }
            }
        }
        catch { /* ignore */ }

        return null;
    }

    private static void RemoveExistingCustomXmlPart(dynamic wb, string id, string chartName)
    {
        try
        {
            var count = Convert.ToInt32(wb.CustomXMLParts.Count);
            for (var i = count; i >= 1; i--)
            {
                dynamic part = wb.CustomXMLParts.Item(i);
                string xml = Convert.ToString(part.XML) ?? string.Empty;
                if (!xml.Contains(CustomXmlNamespace)) continue;
                if ((!string.IsNullOrEmpty(id) && xml.Contains($"id=\"{SecurityElement.Escape(id)}\"")) ||
                    (!string.IsNullOrEmpty(chartName) && xml.Contains($"chartName=\"{SecurityElement.Escape(chartName)}\"")))
                {
                    part.Delete();
                }
            }
        }
        catch { /* ignore */ }
    }

    private static dynamic? TryResolveWorkbook(dynamic chartObject)
    {
        try { return chartObject.Parent.Parent; } catch { return null; }
    }

    private static string SafeChartName(dynamic chartObject)
    {
        try { return Convert.ToString(chartObject.Name) ?? string.Empty; } catch { return string.Empty; }
    }

    private static string SanitizeNameKey(string raw)
    {
        var clean = Regex.Replace(raw ?? "chart", @"[^A-Za-z0-9_]", "_");
        return clean.Length > 24 ? clean.Substring(0, 24) : clean;
    }
}
