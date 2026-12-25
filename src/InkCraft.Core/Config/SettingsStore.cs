using System;
using System.IO;
using System.Text;
using Newtonsoft.Json;

namespace InkCraft.Core.Config;

public sealed class SettingsStore
{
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
        if (string.IsNullOrWhiteSpace(s.DefaultThemeId)) s.DefaultThemeId = "ink_blue_orange";
        if (string.IsNullOrWhiteSpace(s.DefaultCanvasPreset)) s.DefaultCanvasPreset = "standard_report";
        if (s.LogLevel != "Error" && s.LogLevel != "Warn" && s.LogLevel != "Info")
        {
            s.LogLevel = "Warn";
        }
    }
}
