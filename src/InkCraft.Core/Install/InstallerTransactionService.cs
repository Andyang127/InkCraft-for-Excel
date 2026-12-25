using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Win32;

namespace InkCraft.Core.Install;

public sealed class InstallerOpResult
{
    public bool Success { get; set; }
    public bool RequiresManualRepair { get; set; }
    public string Message { get; set; } = string.Empty;

    public static InstallerOpResult Ok(string message) => new() { Success = true, Message = message };
    public static InstallerOpResult Fail(string message, bool manualRepair = false) =>
        new() { Success = false, RequiresManualRepair = manualRepair, Message = message };
}

public sealed class InstallerTransactionService
{
    public static readonly string[] GuardedHostProcessNames = { "EXCEL", "et", "wps", "wpsoffice" };
    private static readonly Regex InkCraftWpsDirRegex = new(@"^InkCraft_\d+\.\d+\.\d+$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
    private readonly Func<IReadOnlyList<string>> _runningHostsProvider;

    public InstallerTransactionService(Func<IReadOnlyList<string>>? runningHostsProvider = null)
    {
        _runningHostsProvider = runningHostsProvider ?? DetectRunningHostProcesses;
    }

    public static IReadOnlyList<string> DetectRunningHostProcesses()
    {
        var found = new List<string>();
        foreach (var procName in GuardedHostProcessNames)
        {
            try
            {
                if (Process.GetProcessesByName(procName).Length > 0)
                {
                    found.Add(procName);
                }
            }
            catch { /* ignore inaccessible process */ }
        }
        return found;
    }

    public static string? ResolveExcelExePath()
    {
        string? FromReg(RegistryKey root, string subKey, string? valueName = null)
        {
            using var k = root.OpenSubKey(subKey);
            var val = k?.GetValue(valueName) as string;
            return !string.IsNullOrWhiteSpace(val) && File.Exists(val) ? val : null;
        }

        var appPath =
            FromReg(Registry.LocalMachine, @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe") ??
            FromReg(Registry.CurrentUser, @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe");
        if (appPath != null) return appPath;

        using (var c2r = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"))
        {
            var clientFolder = c2r?.GetValue("ClientFolder") as string;
            if (!string.IsNullOrWhiteSpace(clientFolder))
            {
                var candidate = Path.Combine(clientFolder, "Office16", "EXCEL.EXE");
                if (File.Exists(candidate)) return candidate;
            }
        }

        var fallbacks = new[]
        {
            @"C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE",
            @"C:\Program Files (x86)\Microsoft Office\Root\Office16\EXCEL.EXE",
            @"C:\Program Files\Microsoft Office\Office16\EXCEL.EXE",
            @"C:\Program Files (x86)\Microsoft Office\Office16\EXCEL.EXE"
        };
        return fallbacks.FirstOrDefault(File.Exists);
    }

    private InstallerOpResult? EnsureHostsClosed()
    {
        var running = _runningHostsProvider();
        if (running.Count > 0)
        {
            return InstallerOpResult.Fail(
                $"检测到宿主进程仍在运行：{string.Join(", ", running)}。请先手动保存并关闭 Excel / WPS 后重试（安装程序严禁强杀进程）。");
        }
        return null;
    }

    public InstallerOpResult InstallExcel(
        string optionsSubKey,
        string xllPath,
        string detectedExcelVersion,
        PeBitness detectedBitness,
        string excelExePath,
        string manifestPath,
        string appVersion)
    {
        var guard = EnsureHostsClosed();
        if (guard != null) return guard;

        var loadRes = InstallManifestStore.TryLoad(manifestPath);
        if (loadRes.Status == ManifestLoadStatus.Corrupted)
        {
            return InstallerOpResult.Fail(
                $"install-manifest.json 已损坏（{loadRes.ErrorMessage}），已切换只读修复指引模式，严禁自动修改 OPENx。",
                manualRepair: true);
        }

        var existing = ReadStringValues(optionsSubKey);
        var normalizedNew = Path.GetFullPath(xllPath);
        var previousRegistered = loadRes.Manifest?.Excel?.RegisteredXllPath;

        OpenRegistryPlan plan;
        if (!string.IsNullOrWhiteSpace(previousRegistered) &&
            !string.Equals(Path.GetFullPath(previousRegistered!), normalizedNew, StringComparison.OrdinalIgnoreCase))
        {
            // Upgrade across bitness or directory: remove previous registered path & register new one in a single diff plan
            var unregisterOld = ExcelOpenRegistryPlanner.PlanUnregister(existing, previousRegistered!);
            var afterUnregister = new Dictionary<string, string>(existing, StringComparer.OrdinalIgnoreCase);
            foreach (var kvp in unregisterOld.ValuesToSet) afterUnregister[kvp.Key] = kvp.Value;
            foreach (var del in unregisterOld.KeysToDelete) afterUnregister.Remove(del);

            var registerNew = ExcelOpenRegistryPlanner.PlanRegister(afterUnregister, normalizedNew);
            var finalState = new Dictionary<string, string>(afterUnregister, StringComparer.OrdinalIgnoreCase);
            foreach (var kvp in registerNew.ValuesToSet) finalState[kvp.Key] = kvp.Value;

            plan = BuildDiffPlan(existing, finalState);
        }
        else
        {
            plan = ExcelOpenRegistryPlanner.PlanRegister(existing, normalizedNew);
        }

        try
        {
            ApplyRegistryPlan(optionsSubKey, plan);
        }
        catch (Exception ex)
        {
            TryRollbackRegistryPlan(optionsSubKey, plan);
            return InstallerOpResult.Fail($"写入 Excel 注册表失败并已执行差异回滚：{ex.Message}");
        }

        try
        {
            var manifest = loadRes.Manifest ?? new InstallManifest { ManifestVersion = 1 };
            manifest.AppVersion = appVersion;
            manifest.InstalledAt = DateTimeOffset.Now.ToString("O");
            manifest.Excel = new ExcelInstallRecord
            {
                DetectedVersion = detectedExcelVersion,
                Bitness = detectedBitness,
                ExePath = excelExePath,
                OptionsRegPath = @"HKCU\" + optionsSubKey,
                RegisteredXllPath = normalizedNew
            };
            InstallManifestStore.SaveAtomic(manifestPath, manifest);
            return InstallerOpResult.Ok($"Excel 加载项已注册（{detectedBitness}）：{string.Join(", ", plan.ValuesToSet.Keys)}");
        }
        catch (Exception ex)
        {
            TryRollbackRegistryPlan(optionsSubKey, plan);
            return InstallerOpResult.Fail($"保存 install-manifest.json 失败并已回滚注册表：{ex.Message}");
        }
    }

    public InstallerOpResult UninstallExcel(string optionsSubKey, string manifestPath, string? fallbackInstallDir = null)
    {
        var guard = EnsureHostsClosed();
        if (guard != null) return guard;

        var loadRes = InstallManifestStore.TryLoad(manifestPath);
        if (loadRes.Status == ManifestLoadStatus.Corrupted)
        {
            return InstallerOpResult.Fail(
                $"install-manifest.json 已损坏（{loadRes.ErrorMessage}），进入只读修复指引模式，严禁自动重排 OPENx。",
                manualRepair: true);
        }

        var candidates = new List<string>();
        if (loadRes.Status == ManifestLoadStatus.Loaded && !string.IsNullOrWhiteSpace(loadRes.Manifest?.Excel?.RegisteredXllPath))
        {
            candidates.Add(loadRes.Manifest!.Excel!.RegisteredXllPath);
        }
        else if (!string.IsNullOrWhiteSpace(fallbackInstallDir))
        {
            // Manifest missing (not corrupted): fall back strictly to exact normalized InkCraft XLL paths in install dir
            candidates.Add(Path.Combine(fallbackInstallDir!, "InkCraft-AddIn64.xll"));
            candidates.Add(Path.Combine(fallbackInstallDir!, "InkCraft-AddIn.xll"));
        }

        if (candidates.Count == 0)
        {
            return InstallerOpResult.Ok("未发现已记录的 Excel 注册项，跳过卸载。");
        }

        var existing = ReadStringValues(optionsSubKey);
        var currentState = new Dictionary<string, string>(existing, StringComparer.OrdinalIgnoreCase);
        var matchedAny = false;

        foreach (var candidate in candidates)
        {
            var step = ExcelOpenRegistryPlanner.PlanUnregister(currentState, candidate);
            if (!step.MatchedAny) continue;
            matchedAny = true;
            foreach (var kvp in step.ValuesToSet) currentState[kvp.Key] = kvp.Value;
            foreach (var del in step.KeysToDelete) currentState.Remove(del);
        }

        if (matchedAny)
        {
            var diffPlan = BuildDiffPlan(existing, currentState);
            try
            {
                ApplyRegistryPlan(optionsSubKey, diffPlan);
            }
            catch (Exception ex)
            {
                TryRollbackRegistryPlan(optionsSubKey, diffPlan);
                return InstallerOpResult.Fail($"卸载 Excel OPENx 失败并已差异回滚：{ex.Message}");
            }
        }

        if (loadRes.Manifest != null)
        {
            loadRes.Manifest.Excel = null;
            SaveOrRemoveEmptyManifest(manifestPath, loadRes.Manifest);
        }
        return InstallerOpResult.Ok("Excel 加载项已安全卸载并完成 OPENx 紧缩重排。");
    }

    public InstallerOpResult InstallWps(
        string publishXmlPath,
        string wpsDistDir,
        string manifestPath,
        string appVersion,
        string? overrideUrl)
    {
        var guard = EnsureHostsClosed();
        if (guard != null) return guard;

        var loadRes = InstallManifestStore.TryLoad(manifestPath);
        if (loadRes.Status == ManifestLoadStatus.Corrupted)
        {
            return InstallerOpResult.Fail(
                $"install-manifest.json 已损坏（{loadRes.ErrorMessage}），已切至只读修复指引模式。",
                manualRepair: true);
        }

        var normalizedVersion = WpsPublishXmlHelper.NormalizeWpsVersion(appVersion);
        var jsaddonsDir = Path.GetDirectoryName(publishXmlPath)!;
        Directory.CreateDirectory(jsaddonsDir);

        string? deployedPluginDir = null;
        string url;
        if (string.IsNullOrWhiteSpace(overrideUrl))
        {
            // Deploy offline bundle into WPS standard %APPDATA%\kingsoft\wps\jsaddons\<name>_<version>\
            deployedPluginDir = Path.Combine(jsaddonsDir, $"InkCraft_{normalizedVersion}");
            if (Directory.Exists(wpsDistDir))
            {
                if (Directory.Exists(deployedPluginDir))
                {
                    try { Directory.Delete(deployedPluginDir, recursive: true); } catch { /* ignore */ }
                }
                CopyDirectoryRecursive(wpsDistDir, deployedPluginDir);
            }
            url = WpsPublishXmlHelper.ToWpsFileUrl(deployedPluginDir);
        }
        else
        {
            url = overrideUrl!;
        }

        var usesLoopback = url.StartsWith("http://127.0.0.1", StringComparison.OrdinalIgnoreCase);

        var existedBefore = File.Exists(publishXmlPath);
        byte[]? priorBytes = existedBefore ? File.ReadAllBytes(publishXmlPath) : null;
        var existingXml = existedBefore ? Encoding.UTF8.GetString(priorBytes!) : null;
        var updatedXml = WpsPublishXmlHelper.Upsert(existingXml, "InkCraft", "et", url, normalizedVersion);
        WpsPublishXmlHelper.WriteAtomicUtf8NoBom(publishXmlPath, updatedXml);

        var previousDeployedDir = loadRes.Manifest?.Wps?.DeployedPluginDir;

        try
        {
            var manifest = loadRes.Manifest ?? new InstallManifest { ManifestVersion = 1 };
            manifest.AppVersion = appVersion;
            manifest.InstalledAt = DateTimeOffset.Now.ToString("O");
            manifest.Wps = new WpsInstallRecord
            {
                PublishXmlPath = publishXmlPath,
                PluginName = "InkCraft",
                PluginUrl = url,
                DeployedPluginDir = deployedPluginDir,
                UsesLoopback = usesLoopback
            };
            InstallManifestStore.SaveAtomic(manifestPath, manifest);

            if (!string.IsNullOrWhiteSpace(previousDeployedDir) &&
                !string.Equals(previousDeployedDir, deployedPluginDir, StringComparison.OrdinalIgnoreCase) &&
                Directory.Exists(previousDeployedDir))
            {
                try { Directory.Delete(previousDeployedDir, recursive: true); } catch { /* ignore */ }
            }

            return InstallerOpResult.Ok($"WPS publish.xml 已注册：{url}");
        }
        catch (Exception ex)
        {
            try
            {
                if (existedBefore && priorBytes != null) File.WriteAllBytes(publishXmlPath, priorBytes);
                else if (!existedBefore && File.Exists(publishXmlPath)) File.Delete(publishXmlPath);
            }
            catch { /* best-effort rollback */ }
            return InstallerOpResult.Fail($"保存 install-manifest.json 失败并已回滚 publish.xml：{ex.Message}");
        }
    }

    public InstallerOpResult UninstallWps(string publishXmlPath, string manifestPath)
    {
        var guard = EnsureHostsClosed();
        if (guard != null) return guard;

        var loadRes = InstallManifestStore.TryLoad(manifestPath);
        if (loadRes.Status == ManifestLoadStatus.Corrupted)
        {
            return InstallerOpResult.Fail(
                $"install-manifest.json 已损坏（{loadRes.ErrorMessage}），已切至只读修复指引模式。",
                manualRepair: true);
        }

        if (File.Exists(publishXmlPath))
        {
            var existingXml = File.ReadAllText(publishXmlPath, Encoding.UTF8);
            if (WpsPublishXmlHelper.ContainsPlugin(existingXml, "InkCraft"))
            {
                var cleaned = WpsPublishXmlHelper.Remove(existingXml, "InkCraft");
                WpsPublishXmlHelper.WriteAtomicUtf8NoBom(publishXmlPath, cleaned);
            }
        }

        var deployedDir = loadRes.Manifest?.Wps?.DeployedPluginDir;
        if (!string.IsNullOrWhiteSpace(deployedDir) && Directory.Exists(deployedDir))
        {
            try { Directory.Delete(deployedDir, recursive: true); } catch { /* best-effort cleanup */ }
        }

        // Also clean any orphaned InkCraft_<SemVer> folders inside jsaddons (handles missing manifest or stale previous versions)
        var jsaddonsDir = Path.GetDirectoryName(publishXmlPath);
        if (!string.IsNullOrWhiteSpace(jsaddonsDir) && Directory.Exists(jsaddonsDir))
        {
            foreach (var dir in Directory.GetDirectories(jsaddonsDir))
            {
                var name = Path.GetFileName(dir);
                if (InkCraftWpsDirRegex.IsMatch(name))
                {
                    try { Directory.Delete(dir, recursive: true); } catch { /* best-effort cleanup */ }
                }
            }
        }

        if (loadRes.Manifest != null)
        {
            loadRes.Manifest.Wps = null;
            SaveOrRemoveEmptyManifest(manifestPath, loadRes.Manifest);
        }

        return InstallerOpResult.Ok("WPS publish.xml 中的 InkCraft 节点及离线插件目录已安全移除。");
    }

    private static void SaveOrRemoveEmptyManifest(string manifestPath, InstallManifest manifest)
    {
        if (manifest.Excel == null && manifest.Wps == null)
        {
            if (File.Exists(manifestPath))
            {
                File.Delete(manifestPath);
            }
            return;
        }
        InstallManifestStore.SaveAtomic(manifestPath, manifest);
    }

    private static void CopyDirectoryRecursive(string sourceDir, string targetDir)
    {
        Directory.CreateDirectory(targetDir);
        foreach (var file in Directory.GetFiles(sourceDir))
        {
            var dest = Path.Combine(targetDir, Path.GetFileName(file));
            File.Copy(file, dest, overwrite: true);
        }
        foreach (var subDir in Directory.GetDirectories(sourceDir))
        {
            CopyDirectoryRecursive(subDir, Path.Combine(targetDir, Path.GetFileName(subDir)));
        }
    }

    private static OpenRegistryPlan BuildDiffPlan(
        IDictionary<string, string> before,
        IDictionary<string, string> after)
    {
        var plan = new OpenRegistryPlan { MatchedAny = true };
        foreach (var kvp in after)
        {
            if (!before.TryGetValue(kvp.Key, out var oldVal) || !string.Equals(oldVal, kvp.Value, StringComparison.Ordinal))
            {
                plan.ValuesToSet[kvp.Key] = kvp.Value;
                if (before.TryGetValue(kvp.Key, out var restore))
                {
                    plan.RollbackValuesToRestore[kvp.Key] = restore;
                }
                else
                {
                    plan.RollbackKeysToDelete.Add(kvp.Key);
                }
            }
        }

        foreach (var kvp in before)
        {
            if (!after.ContainsKey(kvp.Key))
            {
                plan.KeysToDelete.Add(kvp.Key);
                plan.RollbackValuesToRestore[kvp.Key] = kvp.Value;
            }
        }
        return plan;
    }

    private static Dictionary<string, string> ReadStringValues(string subKey)
    {
        var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        using var key = Registry.CurrentUser.OpenSubKey(subKey, writable: false);
        if (key == null) return result;

        foreach (var name in key.GetValueNames())
        {
            if (key.GetValue(name) is string str)
            {
                result[name] = str;
            }
        }
        return result;
    }

    private static void ApplyRegistryPlan(string subKey, OpenRegistryPlan plan)
    {
        using var key = Registry.CurrentUser.CreateSubKey(subKey)
            ?? throw new InvalidOperationException($"无法打开或创建注册表项 HKCU\\{subKey}");

        foreach (var kvp in plan.ValuesToSet)
        {
            key.SetValue(kvp.Key, kvp.Value, RegistryValueKind.String);
        }
        foreach (var delKey in plan.KeysToDelete)
        {
            key.DeleteValue(delKey, throwOnMissingValue: false);
        }
    }

    private static void TryRollbackRegistryPlan(string subKey, OpenRegistryPlan plan)
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(subKey, writable: true);
            if (key == null) return;
            foreach (var kvp in plan.RollbackValuesToRestore)
            {
                key.SetValue(kvp.Key, kvp.Value, RegistryValueKind.String);
            }
            foreach (var delKey in plan.RollbackKeysToDelete)
            {
                key.DeleteValue(delKey, throwOnMissingValue: false);
            }
        }
        catch
        {
            // Best-effort diff rollback
        }
    }
}
