using System;
using System.IO;
using System.Text;
using InkCraft.Core.Install;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Microsoft.Win32;

namespace InkCraft.Core.Tests;

[TestClass]
public class InstallerLifecycleTests
{
    private static string FindRepoRoot()
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "InkCraft.sln")))
            {
                return dir.FullName;
            }
            dir = dir.Parent;
        }
        throw new DirectoryNotFoundException("Could not locate InkCraft.sln.");
    }

    [TestMethod]
    public void SemVerComparer_OrdersPrereleaseBelowReleaseAndComparesSegments()
    {
        Assert.IsTrue(SemVerComparer.Compare("0.1.0-poc1", "0.1.0") < 0);
        Assert.IsTrue(SemVerComparer.Compare("0.1.0-poc1", "0.1.0-poc2") < 0);
        Assert.AreEqual(0, SemVerComparer.Compare("0.1.0-poc1", "0.1.0-poc1"));
        Assert.IsTrue(SemVerComparer.Compare("0.1.0", "0.1.1") < 0);
        Assert.IsTrue(SemVerComparer.Compare("0.2.0", "0.1.9") > 0);
        Assert.IsTrue(SemVerComparer.Compare("1.0.0", "0.99.99") > 0);
    }

    [TestMethod]
    public void ReinstallSameVersion_AndFullUninstall_PreservesSettingsAndRemovesManifestCleanly()
    {
        var token = Guid.NewGuid().ToString("N");
        var tempRoot = Path.Combine(Path.GetTempPath(), "InkCraft_Life_" + token);
        var installDir = Path.Combine(tempRoot, "InkCraft");
        var wpsSrc = Path.Combine(installDir, "wps");
        var publishXml = Path.Combine(tempRoot, "jsaddons", "publish.xml");
        var regSubKey = $@"Software\InkCraftTest_{token}\Excel\Options";
        Directory.CreateDirectory(wpsSrc);
        File.WriteAllText(Path.Combine(wpsSrc, "ribbon.xml"), "<customUI/>");
        var xll64 = Path.Combine(installDir, "InkCraft-AddIn64.xll");
        File.WriteAllText(xll64, "dummy");
        var settingsPath = Path.Combine(installDir, "settings.json");
        File.WriteAllText(settingsPath, "{\"theme\":\"ink_blue_orange\"}");
        var manifestPath = Path.Combine(installDir, "install-manifest.json");

        try
        {
            using (var k = Registry.CurrentUser.CreateSubKey(regSubKey))
            {
                k!.SetValue("OPEN", "/A \"FormulaUDF.UDF\"", RegistryValueKind.String);
            }

            var svc = new InstallerTransactionService(runningHostsProvider: () => Array.Empty<string>());

            // Initial install
            Assert.IsTrue(svc.InstallExcel(regSubKey, xll64, "16.0", PeBitness.X64, "excel.exe", manifestPath, "0.1.0-poc1").Success);
            Assert.IsTrue(svc.InstallWps(publishXml, wpsSrc, manifestPath, "0.1.0-poc1", null).Success);

            // Same-version reinstall (repair)
            Assert.IsTrue(svc.InstallExcel(regSubKey, xll64, "16.0", PeBitness.X64, "excel.exe", manifestPath, "0.1.0-poc1").Success);
            Assert.IsTrue(svc.InstallWps(publishXml, wpsSrc, manifestPath, "0.1.0-poc1", null).Success);

            Assert.AreEqual("{\"theme\":\"ink_blue_orange\"}", File.ReadAllText(settingsPath));
            using (var k = Registry.CurrentUser.OpenSubKey(regSubKey))
            {
                Assert.AreEqual("/A \"FormulaUDF.UDF\"", k!.GetValue("OPEN"));
                Assert.AreEqual($"\"{xll64}\"", k.GetValue("OPEN1"));
                Assert.IsNull(k.GetValue("OPEN2"), "Reinstall must not duplicate OPEN entries.");
            }

            // Full uninstall of both hosts removes install-manifest.json so {app} cleans up completely
            Assert.IsTrue(svc.UninstallExcel(regSubKey, manifestPath).Success);
            Assert.IsTrue(svc.UninstallWps(publishXml, manifestPath).Success);
            Assert.IsFalse(File.Exists(manifestPath), "Empty install-manifest.json must be deleted after both hosts are uninstalled.");
            Assert.IsTrue(File.Exists(settingsPath), "CLI uninstall must not silently delete user settings.json.");
        }
        finally
        {
            if (Directory.Exists(tempRoot)) Directory.Delete(tempRoot, true);
            try { Registry.CurrentUser.DeleteSubKeyTree($@"Software\InkCraftTest_{token}", false); } catch { /* ignore */ }
        }
    }

    [TestMethod]
    public void InnoSetupScript_EnforcesWindows11SupportChineseUiVersionLifecycleAndWin32ProcessCheck()
    {
        var issPath = Path.Combine(FindRepoRoot(), "installer", "InkCraft.iss");
        var bytes = File.ReadAllBytes(issPath);
        Assert.IsTrue(bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF,
            "InkCraft.iss must be UTF-8 with BOM for reliable Chinese rendering across Inno Setup 6 versions.");

        var text = Encoding.UTF8.GetString(bytes);
        Assert.IsTrue(text.Contains("ChineseSimplified.isl"), "Must use Simplified Chinese language file.");
        Assert.IsTrue(text.Contains("MinVersion=10.0"), "Must declare Windows 10/11 MinVersion=10.0.");
        Assert.IsTrue(text.Contains("ArchitecturesInstallIn64BitMode=x64compatible"), "Must support Windows 11 64-bit mode.");
        Assert.IsTrue(text.Contains("PrivilegesRequired=lowest"), "Must remain non-admin per spec §9.2.");
        Assert.IsTrue(text.Contains("CloseApplications=no"), "Must disable Restart Manager auto-kill.");
        Assert.IsTrue(text.Contains("SetupMutex="), "Must prevent concurrent installer instances.");
        Assert.IsTrue(text.Contains("CreateToolhelp32Snapshot"), "Must use Win32 API process enumeration instead of cmd/tasklist.");
        Assert.IsFalse(text.Contains("tasklist"), "Must not spawn cmd/tasklist for process detection.");
        Assert.IsTrue(text.Contains("SuppressibleTaskDialogMsgBox"), "Must provide Windows 11 native maintenance dialog on same-version re-run.");
        Assert.IsTrue(text.Contains("CompareSemVer"), "Must detect same-version / upgrade / downgrade.");
        Assert.IsTrue(text.Contains("[Icons]"), "Must create Windows Start Menu uninstall shortcut.");
        Assert.IsTrue(text.Contains("{uninstallexe}"), "Start Menu must expose direct uninstall shortcut.");
        Assert.IsTrue(text.Contains("[UninstallDelete]"), "Must declare [UninstallDelete] for robust directory cleanup.");
        Assert.IsFalse(text.Contains("RegDeleteKeyIncludingSubkeys(HKCU32, UNINSTALL_SUBKEY)"),
            "CRITICAL: HKCU\\...\\Uninstall is shared between 32/64-bit views on Windows; deleting HKCU32 wipes the active Uninstall key!");
    }

    [TestMethod]
    public void UninstallExcel_WhenManifestMissing_FallsBackToExactInstalledXllPathsAndPreservesOtherPlugins()
    {
        var token = Guid.NewGuid().ToString("N");
        var tempRoot = Path.Combine(Path.GetTempPath(), "InkCraft_Miss_" + token);
        var installDir = Path.Combine(tempRoot, "InkCraft");
        var regSubKey = $@"Software\InkCraftTest_{token}\Excel\Options";
        Directory.CreateDirectory(installDir);
        var xll64 = Path.Combine(installDir, "InkCraft-AddIn64.xll");

        try
        {
            using (var k = Registry.CurrentUser.CreateSubKey(regSubKey))
            {
                k!.SetValue("OPEN", "/A \"FormulaUDF.UDF\"", RegistryValueKind.String);
                k.SetValue("OPEN1", $"\"{xll64}\"", RegistryValueKind.String);
                k.SetValue("OPEN2", "/R \"D:\\Other\\OtherInkCraftLike.xll\"", RegistryValueKind.String);
            }

            var missingManifest = Path.Combine(installDir, "install-manifest.json");
            var svc = new InstallerTransactionService(runningHostsProvider: () => Array.Empty<string>());
            var res = svc.UninstallExcel(regSubKey, missingManifest, fallbackInstallDir: installDir);

            Assert.IsTrue(res.Success, res.Message);
            using (var k = Registry.CurrentUser.OpenSubKey(regSubKey))
            {
                Assert.AreEqual("/A \"FormulaUDF.UDF\"", k!.GetValue("OPEN"));
                Assert.AreEqual("/R \"D:\\Other\\OtherInkCraftLike.xll\"", k.GetValue("OPEN1"));
                Assert.IsNull(k.GetValue("OPEN2"));
            }
        }
        finally
        {
            if (Directory.Exists(tempRoot)) Directory.Delete(tempRoot, true);
            try { Registry.CurrentUser.DeleteSubKeyTree($@"Software\InkCraftTest_{token}", false); } catch { /* ignore */ }
        }
    }

    [TestMethod]
    public void UninstallExcel_WhenManifestCorrupted_StillRefusesEvenWithFallbackInstallDir()
    {
        var token = Guid.NewGuid().ToString("N");
        var tempRoot = Path.Combine(Path.GetTempPath(), "InkCraft_Corr_" + token);
        var installDir = Path.Combine(tempRoot, "InkCraft");
        var regSubKey = $@"Software\InkCraftTest_{token}\Excel\Options";
        Directory.CreateDirectory(installDir);
        var xll64 = Path.Combine(installDir, "InkCraft-AddIn64.xll");
        var manifestPath = Path.Combine(installDir, "install-manifest.json");
        File.WriteAllText(manifestPath, "{ corrupted");

        try
        {
            using (var k = Registry.CurrentUser.CreateSubKey(regSubKey))
            {
                k!.SetValue("OPEN1", $"\"{xll64}\"", RegistryValueKind.String);
            }

            var svc = new InstallerTransactionService(runningHostsProvider: () => Array.Empty<string>());
            var res = svc.UninstallExcel(regSubKey, manifestPath, fallbackInstallDir: installDir);

            Assert.IsFalse(res.Success);
            Assert.IsTrue(res.RequiresManualRepair);
            using (var k = Registry.CurrentUser.OpenSubKey(regSubKey))
            {
                Assert.AreEqual($"\"{xll64}\"", k!.GetValue("OPEN1"));
            }
        }
        finally
        {
            if (Directory.Exists(tempRoot)) Directory.Delete(tempRoot, true);
            try { Registry.CurrentUser.DeleteSubKeyTree($@"Software\InkCraftTest_{token}", false); } catch { /* ignore */ }
        }
    }

    [TestMethod]
    public void UninstallWps_WhenManifestMissing_RemovesNodeAndMatchingInkCraftSemVerDirsOnly()
    {
        var token = Guid.NewGuid().ToString("N");
        var tempRoot = Path.Combine(Path.GetTempPath(), "InkCraft_WpsMiss_" + token);
        var jsaddons = Path.Combine(tempRoot, "jsaddons");
        var publishXml = Path.Combine(jsaddons, "publish.xml");
        var currentVerDir = Path.Combine(jsaddons, "InkCraft_0.1.0");
        var staleVerDir = Path.Combine(jsaddons, "InkCraft_0.0.9");
        var unrelatedDir = Path.Combine(jsaddons, "InkCraftOther_1.0.0");

        Directory.CreateDirectory(currentVerDir);
        Directory.CreateDirectory(staleVerDir);
        Directory.CreateDirectory(unrelatedDir);
        File.WriteAllText(Path.Combine(currentVerDir, "ribbon.xml"), "<customUI/>");
        File.WriteAllText(Path.Combine(staleVerDir, "ribbon.xml"), "<customUI/>");
        File.WriteAllText(Path.Combine(unrelatedDir, "ribbon.xml"), "<customUI/>");
        File.WriteAllText(
            publishXml,
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<jsplugins>\n  <jsplugin name=\"OtherAddin\" type=\"et\" url=\"http://127.0.0.1:9000/\" version=\"1.0.0\" enable=\"true\"/>\n  <jsplugin name=\"InkCraft\" type=\"et\" url=\"file:///C:/x/\" version=\"0.1.0\" enable=\"true\"/>\n</jsplugins>\n",
            new UTF8Encoding(false));

        try
        {
            var svc = new InstallerTransactionService(runningHostsProvider: () => Array.Empty<string>());
            var res = svc.UninstallWps(publishXml, Path.Combine(tempRoot, "missing-manifest.json"));

            Assert.IsTrue(res.Success, res.Message);
            var xmlAfter = File.ReadAllText(publishXml, Encoding.UTF8);
            Assert.IsTrue(xmlAfter.Contains("OtherAddin"));
            Assert.IsFalse(xmlAfter.Contains("InkCraft"));
            Assert.IsFalse(Directory.Exists(currentVerDir), "Current InkCraft_0.1.0 dir must be cleaned.");
            Assert.IsFalse(Directory.Exists(staleVerDir), "Stale InkCraft_0.0.9 dir must be cleaned.");
            Assert.IsTrue(Directory.Exists(unrelatedDir), "Unrelated InkCraftOther_1.0.0 dir must NOT be touched.");
        }
        finally
        {
            if (Directory.Exists(tempRoot)) Directory.Delete(tempRoot, true);
        }
    }
}
