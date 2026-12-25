using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Newtonsoft.Json;

namespace InkCraft.Core.Config;

public sealed class SettingsStore
{
    private static readonly Regex InvalidFileChars = new(@"[\\/:*?""<>|]+", RegexOptions.Compiled);
    private readonly string _settingsPath;

    public SettingsStore(string? settingsPath = null)
    {
        _settingsPath = string.IsNullOrWhiteSpace(settingsPath)
            ? GetDefaultSettingsPath()
            : settingsPath!;
    }

    public string SettingsPath => _settingsPath;

    public static string GetDefaultSettingsPath()
    {
        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        return Path.Combine(localAppData, "InkCraft", "settings.json");
    }

    public static string GetLogDirectory()
    {
        var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        return Path.Combine(localAppData, "InkCraft", "logs");
    }

    public InkCraftSettings Load()
    {
        try
        {
            if (!File.Exists(_settingsPath)) return InkCraftSettings.CreateDefault();
            var text = File.ReadAllText(_settingsPath, Encoding.UTF8);
            var parsed = JsonConvert.DeserializeObject<InkCraftSettings>(text);
            if (parsed == null) return InkCraftSettings.CreateDefault();
            Normalize(parsed);
            return parsed;
        }
        catch
        {
            return InkCraftSettings.CreateDefault();
        }
    }

    public void Save(InkCraftSettings settings)
    {
        if (settings == null) throw new ArgumentNullException(nameof(settings));
        Normalize(settings);
        var dir = Path.GetDirectoryName(_settingsPath);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        var json = JsonConvert.SerializeObject(settings, Formatting.Indented);
        var tmpPath = _settingsPath + ".tmp";
        File.WriteAllText(tmpPath, json, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));

        if (File.Exists(_settingsPath))
        {
            File.Replace(tmpPath, _settingsPath, null);
        }
        else
        {
            File.Move(tmpPath, _settingsPath);
        }
    }

    public InkCraftSettings ResetDefaults()
    {
        var def = InkCraftSettings.CreateDefault();
        Save(def);
        return def;
    }

    public static string FormatExportFileName(string? template, string? chartType, string? extension, DateTime? now = null)
    {
        var dt = now ?? DateTime.Now;
        var tpl = string.IsNullOrWhiteSpace(template) ? "InkCraft_{ChartType}_{Date}" : template!.Trim();
        var ct = string.IsNullOrWhiteSpace(chartType) ? "Chart" : chartType!.Trim();
        var raw = tpl
            .Replace("{ChartType}", ct)
            .Replace("{Date}", dt.ToString("yyyyMMdd"))
            .Replace("{Time}", dt.ToString("HHmmss"));
        var safeBase = InvalidFileChars.Replace(raw, "_").Trim('_', ' ');
        if (string.IsNullOrWhiteSpace(safeBase)) safeBase = $"InkCraft_{ct}_{dt:yyyyMMdd}";
        var ext = string.Equals(extension, "emf", StringComparison.OrdinalIgnoreCase) ? "emf" : "png";
        return $"{safeBase}.{ext}";
    }

    private static void Normalize(InkCraftSettings s)
    {
        if (s.DefaultAuxMode != "sameSheetRight" && s.DefaultAuxMode != "dedicatedSheet")
        {
            s.DefaultAuxMode = "sameSheetRight";
        }
        if (s.DefaultExportDpi != 150 && s.DefaultExportDpi != 300 && s.DefaultExportDpi != 600)
        {
            s.DefaultExportDpi = 300;
        }
        if (string.IsNullOrWhiteSpace(s.DefaultThemeId)) s.DefaultThemeId = "fluent_modern";
        if (string.IsNullOrWhiteSpace(s.DefaultCanvasPreset)) s.DefaultCanvasPreset = "standard_report";
        if (s.LogLevel != "Error" && s.LogLevel != "Warn" && s.LogLevel != "Info")
        {
            s.LogLevel = "Warn";
        }
        if (string.IsNullOrWhiteSpace(s.DefaultFontFamily))
        {
            s.DefaultFontFamily = "Microsoft YaHei UI";
        }
        if (s.StyleRollbackCapacity != 5 && s.StyleRollbackCapacity != 10 && s.StyleRollbackCapacity != 20)
        {
            s.StyleRollbackCapacity = 20;
        }
        if (!string.Equals(s.DefaultExportFormat, "png", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(s.DefaultExportFormat, "emf", StringComparison.OrdinalIgnoreCase))
        {
            s.DefaultExportFormat = "png";
        }
        else
        {
            s.DefaultExportFormat = s.DefaultExportFormat.ToLowerInvariant();
        }
        if (string.IsNullOrWhiteSpace(s.ExportFileNameTemplate))
        {
            s.ExportFileNameTemplate = "InkCraft_{ChartType}_{Date}";
        }
        if (!string.Equals(s.SuccessFeedbackMode, "toast", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(s.SuccessFeedbackMode, "dialog", StringComparison.OrdinalIgnoreCase))
        {
            s.SuccessFeedbackMode = "toast";
        }
        else
        {
            s.SuccessFeedbackMode = s.SuccessFeedbackMode.ToLowerInvariant();
        }
    }
}
