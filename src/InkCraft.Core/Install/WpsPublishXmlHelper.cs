using System;
using System.IO;
using System.Linq;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;

namespace InkCraft.Core.Install;

public static class WpsPublishXmlHelper
{
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

    public static string ToWpsFileUrl(string localDirPath)
    {
        var normalized = localDirPath.Replace('\\', '/').TrimEnd('/');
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
        var escapedName = SecurityElement.Escape(name) ?? name;
        var escapedType = SecurityElement.Escape(type) ?? type;
        var escapedUrl = SecurityElement.Escape(url) ?? url;
        var escapedVersion = SecurityElement.Escape(version) ?? version;
        var nodeLine = $"  <jsplugin name=\"{escapedName}\" type=\"{escapedType}\" url=\"{escapedUrl}\" version=\"{escapedVersion}\"/>";

        if (string.IsNullOrWhiteSpace(existingXml) || existingXml!.IndexOf("<jsplugins", StringComparison.OrdinalIgnoreCase) < 0)
        {
            return $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<jsplugins>\n{nodeLine}\n</jsplugins>\n";
        }

        var cleaned = Remove(existingXml, name);
        return Regex.Replace(cleaned, @"</jsplugins>", nodeLine + "\n</jsplugins>", RegexOptions.IgnoreCase);
    }

    public static string Remove(string existingXml, string pluginName)
    {
        var escapedName = Regex.Escape(SecurityElement.Escape(pluginName) ?? pluginName);
        var pattern = $@"^[ \t]*<jsplugin\b[^>]*\bname=""{escapedName}""[^>]*/?>[ \t]*\r?\n?";
        return Regex.Replace(existingXml, pattern, string.Empty, RegexOptions.IgnoreCase | RegexOptions.Multiline);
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
}
