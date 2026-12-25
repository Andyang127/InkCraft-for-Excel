using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Newtonsoft.Json;

namespace InkCraft.Core.Install;

public enum ManifestLoadStatus
{
    Missing,
    Loaded,
    Corrupted
}

public sealed class ExcelInstallRecord
{
    [JsonProperty("detectedVersion")]
    public string DetectedVersion { get; set; } = string.Empty;

    [JsonProperty("bitness")]
    public PeBitness Bitness { get; set; }

    [JsonProperty("exePath")]
    public string ExePath { get; set; } = string.Empty;

    [JsonProperty("optionsRegPath")]
    public string OptionsRegPath { get; set; } = string.Empty;

    [JsonProperty("registeredXllPath")]
    public string RegisteredXllPath { get; set; } = string.Empty;
}

public sealed class WpsInstallRecord
{
    [JsonProperty("publishXmlPath")]
    public string PublishXmlPath { get; set; } = string.Empty;

    [JsonProperty("pluginName")]
    public string PluginName { get; set; } = "InkCraft";

    [JsonProperty("pluginUrl")]
    public string PluginUrl { get; set; } = string.Empty;

    [JsonProperty("deployedPluginDir")]
    public string? DeployedPluginDir { get; set; }

    [JsonProperty("usesLoopback")]
    public bool UsesLoopback { get; set; }
}

public sealed class InstallManifest
{
    [JsonProperty("manifestVersion")]
    public int ManifestVersion { get; set; } = 1;

    [JsonProperty("appVersion")]
    public string AppVersion { get; set; } = string.Empty;

    [JsonProperty("installedAt")]
    public string InstalledAt { get; set; } = string.Empty;

    [JsonProperty("excel")]
    public ExcelInstallRecord? Excel { get; set; }

    [JsonProperty("wps")]
    public WpsInstallRecord? Wps { get; set; }

    [JsonProperty("files")]
    public List<string> Files { get; set; } = new();
}

public sealed class InstallManifestLoadResult
{
    public ManifestLoadStatus Status { get; set; }
    public InstallManifest? Manifest { get; set; }
    public string? ErrorMessage { get; set; }
}

public static class InstallManifestStore
{
    private static readonly Encoding Utf8NoBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);

    public static void SaveAtomic(string path, InstallManifest manifest)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            throw new ArgumentException("Manifest path is required.", nameof(path));
        }

        var dir = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(dir))
        {
            Directory.CreateDirectory(dir);
        }

        var json = JsonConvert.SerializeObject(manifest, Formatting.Indented);
        var tmpPath = path + ".tmp";

        try
        {
            File.WriteAllText(tmpPath, json, Utf8NoBom);
            // Re-parse tmp file to verify integrity before replacing target
            var verify = JsonConvert.DeserializeObject<InstallManifest>(File.ReadAllText(tmpPath, Utf8NoBom));
            if (verify == null || verify.ManifestVersion < 1)
            {
                throw new InvalidDataException("Manifest verification failed after writing temp file.");
            }

            if (File.Exists(path))
            {
                File.Replace(tmpPath, path, destinationBackupFileName: null);
            }
            else
            {
                File.Move(tmpPath, path);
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

    public static InstallManifestLoadResult TryLoad(string path)
    {
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
        {
            return new InstallManifestLoadResult { Status = ManifestLoadStatus.Missing };
        }

        try
        {
            var raw = File.ReadAllText(path, Utf8NoBom);
            var parsed = JsonConvert.DeserializeObject<InstallManifest>(raw);
            if (parsed == null || parsed.ManifestVersion < 1)
            {
                return new InstallManifestLoadResult
                {
                    Status = ManifestLoadStatus.Corrupted,
                    ErrorMessage = "Manifest missing required manifestVersion >= 1."
                };
            }

            return new InstallManifestLoadResult
            {
                Status = ManifestLoadStatus.Loaded,
                Manifest = parsed
            };
        }
        catch (Exception ex)
        {
            return new InstallManifestLoadResult
            {
                Status = ManifestLoadStatus.Corrupted,
                ErrorMessage = ex.Message
            };
        }
    }
}
