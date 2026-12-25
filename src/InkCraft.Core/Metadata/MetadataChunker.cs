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
    private static readonly JsonSerializerSettings SafeJsonSettings = new()
    {
        Formatting = Formatting.None,
        StringEscapeHandling = StringEscapeHandling.EscapeHtml
    };

    public static string AppendOrReplace(string? existingAltText, InkCraftMetadata metadata)
    {
        var json = JsonConvert.SerializeObject(metadata, SafeJsonSettings);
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
    private const string Base64HeaderPrefix = "b64v1:";

    public static IReadOnlyList<KeyValuePair<string, string>> Chunk(string id, string payload, int maxChunkLen = DefaultMaxChunkLength)
    {
        if (string.IsNullOrWhiteSpace(id))
        {
            throw new ArgumentException("Metadata id is required.", nameof(id));
        }

        if (maxChunkLen <= 20 || maxChunkLen > 240)
        {
            throw new ArgumentOutOfRangeException(nameof(maxChunkLen), "Chunk length must be between 21 and 240 to stay safely below Excel's 255-char COM limit.");
        }

        // Base64 encoding guarantees pure ASCII with zero quotes (no Excel "" doubling overflow) and zero UTF-16 surrogate split.
        var encodedBody = Convert.ToBase64String(Encoding.UTF8.GetBytes(payload ?? string.Empty));
        // Reserve header in chunk 0: "b64v1:<count>:"
        var chunkCount = Math.Max(1, (int)Math.Ceiling((encodedBody.Length + 16.0) / maxChunkLen));
        string framed;
        while (true)
        {
            framed = $"{Base64HeaderPrefix}{chunkCount}:{encodedBody}";
            var needed = Math.Max(1, (int)Math.Ceiling((double)framed.Length / maxChunkLen));
            if (needed == chunkCount)
            {
                break;
            }
            chunkCount = needed;
        }

        var result = new List<KeyValuePair<string, string>>(chunkCount);
        for (var i = 0; i < chunkCount; i++)
        {
            var offset = i * maxChunkLen;
            var len = Math.Min(maxChunkLen, framed.Length - offset);
            result.Add(new KeyValuePair<string, string>(BuildChunkKey(id, i), framed.Substring(offset, len)));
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
        var byIndex = new Dictionary<int, string>();
        foreach (var kvp in entries)
        {
            if (kvp.Key.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) &&
                int.TryParse(kvp.Key.Substring(prefix.Length), out var idx) &&
                idx >= 0)
            {
                byIndex[idx] = kvp.Value;
            }
        }

        if (!byIndex.TryGetValue(0, out var firstChunk))
        {
            return null;
        }

        if (firstChunk.StartsWith(Base64HeaderPrefix, StringComparison.Ordinal))
        {
            var rest = firstChunk.Substring(Base64HeaderPrefix.Length);
            var sep = rest.IndexOf(':');
            if (sep <= 0 || !int.TryParse(rest.Substring(0, sep), out var expectedCount) || expectedCount <= 0)
            {
                return null;
            }

            var sb = new StringBuilder();
            sb.Append(rest.Substring(sep + 1));
            for (var i = 1; i < expectedCount; i++)
            {
                if (!byIndex.TryGetValue(i, out var part))
                {
                    return null;
                }
                sb.Append(part);
            }

            try
            {
                return Encoding.UTF8.GetString(Convert.FromBase64String(sb.ToString()));
            }
            catch
            {
                return null;
            }
        }

        // Legacy raw fallback support
        var ordered = byIndex.OrderBy(m => m.Key).ToList();
        for (var i = 0; i < ordered.Count; i++)
        {
            if (ordered[i].Key != i) return null;
        }

        var legacy = new StringBuilder();
        foreach (var part in ordered) legacy.Append(part.Value);
        return legacy.ToString();
    }

    public static string BuildChunkKey(string id, int index) => $"_InkCraft_Meta_{id}_{index}";
}
