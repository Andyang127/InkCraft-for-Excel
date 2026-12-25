using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace InkCraft.Core.Install;

public static class WpsPublishXmlHelper
{
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

    public static string NormalizeWpsVersion(string version)
    {
        if (string.IsNullOrWhiteSpace(version))
        {
            return "0.1.0";
        }
        var match = Regex.Match(version.Trim(), @"^\d+\.\d+\.\d+");
        return match.Success ? match.Value : "0.1.0";
    }

    public static string ToWpsFileUrl(string localDirPath)
    {
        var fullPath = Path.GetFullPath(localDirPath);
        var normalized = fullPath.Replace('\\', '/').TrimEnd('/');
        var segments = normalized.Split('/');
        for (var i = 0; i < segments.Length; i++)
        {
            if (i == 0 && Regex.IsMatch(segments[i], "^[A-Za-z]:$"))
            {
                continue;
            }
            segments[i] = Uri.EscapeDataString(segments[i]);
        }
        return "file:///" + string.Join("/", segments) + "/";
    }

    public static string Upsert(string? existingXml, string name, string type, string url, string version)
    {
        var doc = ParseOrCreateDocument(existingXml);
        var root = doc.Root!;
        var normalizedVersion = NormalizeWpsVersion(version);
        var isHttp = url.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                     url.StartsWith("https://", StringComparison.OrdinalIgnoreCase);

        RemoveNodesByName(root, name);
        root.Add(new XElement(
            isHttp ? "jspluginonline" : "jsplugin",
            new XAttribute("name", name),
            new XAttribute("type", type),
            new XAttribute("url", url),
            new XAttribute("version", normalizedVersion),
            new XAttribute("enable", "true")));

        return SerializeUtf8(doc);
    }

    public static string Remove(string existingXml, string pluginName)
    {
        if (string.IsNullOrWhiteSpace(existingXml))
        {
            return existingXml ?? string.Empty;
        }

        var doc = ParseOrCreateDocument(existingXml);
        var removedCount = RemoveNodesByName(doc.Root!, pluginName);
        if (removedCount == 0)
        {
            return existingXml;
        }

        return SerializeUtf8(doc);
    }

    public static bool ContainsPlugin(string existingXml, string pluginName)
    {
        if (string.IsNullOrWhiteSpace(existingXml))
        {
            return false;
        }

        try
        {
            var doc = XDocument.Parse(existingXml);
            return doc.Root?.Elements()
                .Any(e => IsPluginElement(e) &&
                          string.Equals((string?)e.Attribute("name"), pluginName, StringComparison.OrdinalIgnoreCase)) == true;
        }
        catch
        {
            return false;
        }
    }

    public static void WriteAtomicUtf8NoBom(string xmlPath, string content)
    {
        var dir = Path.GetDirectoryName(xmlPath);
        if (!string.IsNullOrEmpty(dir))
        {
            Directory.CreateDirectory(dir);
        }

        if (File.Exists(xmlPath))
        {
            File.Copy(xmlPath, xmlPath + ".bak", overwrite: true);
        }

        var tmpPath = xmlPath + ".tmp";
        var clean = content.TrimStart('\uFEFF');
        try
        {
            File.WriteAllText(tmpPath, clean, Utf8NoBom);
            if (File.Exists(xmlPath))
            {
                File.Replace(tmpPath, xmlPath, null);
            }
            else
            {
                File.Move(tmpPath, xmlPath);
            }
        }
        catch
        {
            if (File.Exists(tmpPath))
            {
                try { File.Delete(tmpPath); } catch { /* ignore cleanup error */ }
            }
            throw;
        }
    }

    private static bool IsPluginElement(XElement e) =>
        string.Equals(e.Name.LocalName, "jsplugin", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(e.Name.LocalName, "jspluginonline", StringComparison.OrdinalIgnoreCase);

    private static XDocument ParseOrCreateDocument(string? existingXml)
    {
        if (!string.IsNullOrWhiteSpace(existingXml))
        {
            var doc = XDocument.Parse(existingXml, LoadOptions.None);
            if (doc.Root != null && string.Equals(doc.Root.Name.LocalName, "jsplugins", StringComparison.OrdinalIgnoreCase))
            {
                return doc;
            }
        }

        return new XDocument(
            new XDeclaration("1.0", "UTF-8", null),
            new XElement("jsplugins"));
    }

    private static int RemoveNodesByName(XElement root, string pluginName)
    {
        var matches = root.Elements()
            .Where(e => IsPluginElement(e) &&
                        string.Equals((string?)e.Attribute("name"), pluginName, StringComparison.OrdinalIgnoreCase))
            .ToList();

        foreach (var node in matches)
        {
            node.Remove();
        }
        return matches.Count;
    }

    private static string SerializeUtf8(XDocument doc)
    {
        var settings = new XmlWriterSettings
        {
            Encoding = Utf8NoBom,
            Indent = true,
            IndentChars = "  ",
            NewLineChars = "\n",
            OmitXmlDeclaration = false
        };

        using var ms = new MemoryStream();
        using (var writer = XmlWriter.Create(ms, settings))
        {
            doc.Save(writer);
        }
        return Utf8NoBom.GetString(ms.ToArray()).TrimStart('\uFEFF') + "\n";
    }
}
