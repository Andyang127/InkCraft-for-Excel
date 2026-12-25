using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Newtonsoft.Json;

namespace InkCraft.Core.Metadata;

public static class MetadataEnvelope
{
    private const string Prefix = "<!--INKCRAFT:";
    private const string Suffix = "-->";
    private static readonly Regex EnvelopeRegex = new(@"<!--INKCRAFT:(\{.*?\})-->", RegexOptions.Singleline | RegexOptions.Compiled);

    public static string AppendOrReplace(string? existingAltText, InkCraftMetadata metadata)
    {
        var json = JsonConvert.SerializeObject(metadata, Formatting.None);
        var tag = Prefix + json + Suffix;
        var baseText = existingAltText ?? string.Empty;

        if (EnvelopeRegex.IsMatch(baseText))
        {
            return EnvelopeRegex.Replace(baseText, _ => tag, 1);
        }

        if (string.IsNullOrEmpty(baseText))
        {
            return tag;
        }

        return baseText + "\n" + tag;
    }

    public static InkCraftMetadata? TryExtract(string? altText)
    {
        if (string.IsNullOrEmpty(altText))
        {
            return null;
        }

        var match = EnvelopeRegex.Match(altText);
        if (!match.Success)
        {
            return null;
        }

        try
        {
            return JsonConvert.DeserializeObject<InkCraftMetadata>(match.Groups[1].Value);
        }
        catch
        {
            return null;
        }
    }
}

public static class MetadataChunker
{
    public const int DefaultMaxChunkLength = 200;

    public static IReadOnlyList<KeyValuePair<string, string>> Chunk(string id, string payload, int maxChunkLen = DefaultMaxChunkLength)
    {
        if (string.IsNullOrWhiteSpace(id))
        {
            throw new ArgumentException("Metadata id is required.", nameof(id));
        }

        if (maxChunkLen <= 0 || maxChunkLen > 240)
        {
            throw new ArgumentOutOfRangeException(nameof(maxChunkLen), "Chunk length must be between 1 and 240 to stay safely below Excel's 255-char COM limit.");
        }

        var result = new List<KeyValuePair<string, string>>();
        if (string.IsNullOrEmpty(payload))
        {
            result.Add(new KeyValuePair<string, string>(BuildChunkKey(id, 0), string.Empty));
            return result;
        }

        var index = 0;
        for (var offset = 0; offset < payload.Length; offset += maxChunkLen)
        {
            var len = Math.Min(maxChunkLen, payload.Length - offset);
            result.Add(new KeyValuePair<string, string>(BuildChunkKey(id, index), payload.Substring(offset, len)));
            index++;
        }

        return result;
    }

    public static string? Reassemble(IDictionary<string, string> entries, string id)
    {
        if (entries == null || string.IsNullOrWhiteSpace(id))
        {
            return null;
        }

        var prefix = $"_InkCraft_Meta_{id}_";
        var matched = new List<KeyValuePair<int, string>>();
        foreach (var kvp in entries)
        {
            if (kvp.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
                int.TryParse(kvp.Key.Substring(prefix.Length), out var idx) &&
                idx >= 0)
            {
                matched.Add(new KeyValuePair<int, string>(idx, kvp.Value));
            }
        }

        if (matched.Count == 0)
        {
            return null;
        }

        var ordered = matched.OrderBy(m => m.Key).ToList();
        for (var i = 0; i < ordered.Count; i++)
        {
            if (ordered[i].Key != i)
            {
                return null;
            }
        }

        var sb = new StringBuilder();
        foreach (var part in ordered)
        {
            sb.Append(part.Value);
        }
        return sb.ToString();
    }

    public static string BuildChunkKey(string id, int index) => $"_InkCraft_Meta_{id}_{index}";
}
