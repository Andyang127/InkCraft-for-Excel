using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using InkCraft.Core.Install;
using Microsoft.Win32;
using Newtonsoft.Json;

namespace InkCraft.InstallerCli;

internal static class Program
{
    private const string DefaultExcelOptionsSubKey = @"Software\Microsoft\Office\16.0\Excel\Options";
    private const string DefaultAppVersion = "0.1.0-poc1";

    private static int Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.Error.WriteLine("Usage: InkCraft.InstallerCli <probe|install-excel|uninstall-excel|install-wps|uninstall-wps> [--key value ...]");
            return 2;
        }

        var cmd = args[0].ToLowerInvariant();
        var opts = ParseOptions(args.Skip(1).ToArray());

        var installRoot = opts.TryGetValue("install-dir", out var dir)
            ? dir
            : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "InkCraft");
        var manifestPath = opts.TryGetValue("manifest", out var mp)
            ? mp
            : Path.Combine(installRoot, "install-manifest.json");
        var optionsSubKey = opts.TryGetValue("reg-subkey", out var sk)
            ? sk
            : DefaultExcelOptionsSubKey;
        var publishXmlPath = opts.TryGetValue("publish-xml", out var px)
            ? px
            : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "kingsoft", "wps", "jsaddons", "publish.xml");
        var appVersion = opts.TryGetValue("version", out var v) ? v : DefaultAppVersion;

        var svc = new InstallerTransactionService();

        switch (cmd)
        {
            case "probe":
                return RunProbe(optionsSubKey, publishXmlPath, manifestPath);

            case "install-excel":
            {
                var excelExe = InstallerTransactionService.ResolveExcelExePath();
                if (excelExe == null)
                {
                    Console.WriteLine("Excel not detected on this machine; skipping Excel registration.");
                    return 0;
                }

                var bitness = PeBitnessDetector.DetectFromFile(excelExe);
                if (bitness == PeBitness.Unknown)
                {
                    Console.Error.WriteLine($"Unable to detect PE bitness for {excelExe}.");
                    return 3;
                }

                var xllFile = bitness == PeBitness.X64 ? "InkCraft-AddIn64.xll" : "InkCraft-AddIn.xll";
                var xllPath = opts.TryGetValue("xll", out var customXll)
                    ? customXll
                    : Path.Combine(installRoot, xllFile);

                var ver = FileVersionInfo.GetVersionInfo(excelExe).ProductVersion ?? "16.0";
                var res = svc.InstallExcel(optionsSubKey, xllPath, ver, bitness, excelExe, manifestPath, appVersion);
                Console.WriteLine(res.Message);
                return res.Success ? 0 : (res.RequiresManualRepair ? 4 : 1);
            }

            case "uninstall-excel":
            {
                var res = svc.UninstallExcel(optionsSubKey, manifestPath, fallbackInstallDir: installRoot);
                Console.WriteLine(res.Message);
                return res.Success ? 0 : (res.RequiresManualRepair ? 4 : 1);
            }

            case "install-wps":
            {
                var wpsDir = opts.TryGetValue("wps-dir", out var wd)
                    ? wd
                    : Path.Combine(installRoot, "wps");
                opts.TryGetValue("url", out var overrideUrl);
                var res = svc.InstallWps(publishXmlPath, wpsDir, manifestPath, appVersion, overrideUrl);
                Console.WriteLine(res.Message);
                return res.Success ? 0 : (res.RequiresManualRepair ? 4 : 1);
            }

            case "uninstall-wps":
            {
                var res = svc.UninstallWps(publishXmlPath, manifestPath);
                Console.WriteLine(res.Message);
                return res.Success ? 0 : (res.RequiresManualRepair ? 4 : 1);
            }

            default:
                Console.Error.WriteLine($"Unknown command: {cmd}");
                return 2;
        }
    }

    private static int RunProbe(string optionsSubKey, string publishXmlPath, string manifestPath)
    {
        var excelExe = InstallerTransactionService.ResolveExcelExePath();
        var bitness = excelExe != null ? PeBitnessDetector.DetectFromFile(excelExe) : PeBitness.Unknown;
        var excelVer = excelExe != null ? FileVersionInfo.GetVersionInfo(excelExe).ProductVersion : null;

        var openEntries = new Dictionary<string, string>();
        using (var key = Registry.CurrentUser.OpenSubKey(optionsSubKey))
        {
            if (key != null)
            {
                foreach (var name in key.GetValueNames().Where(n => ExcelOpenRegistryPlanner.TryParseOpenKeyIndex(n, out _)))
                {
                    if (key.GetValue(name) is string val)
                    {
                        openEntries[name] = val;
                    }
                }
            }
        }

        var report = new
        {
            excelExe,
            excelVersion = excelVer,
            excelBitness = bitness.ToString(),
            existingOpenKeys = openEntries,
            wpsPublishXmlPath = publishXmlPath,
            wpsPublishXmlExists = File.Exists(publishXmlPath),
            manifestStatus = InstallManifestStore.TryLoad(manifestPath).Status.ToString(),
            runningHosts = InstallerTransactionService.DetectRunningHostProcesses()
        };

        Console.WriteLine(JsonConvert.SerializeObject(report, Formatting.Indented));
        return 0;
    }

    private static Dictionary<string, string> ParseOptions(string[] args)
    {
        var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < args.Length; i++)
        {
            if (args[i].StartsWith("--", StringComparison.Ordinal) && i + 1 < args.Length)
            {
                map[args[i].Substring(2)] = args[i + 1];
                i++;
            }
        }
        return map;
    }
}
