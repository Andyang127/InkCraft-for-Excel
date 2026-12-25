using System;
using System.IO;
using System.Text;
using InkCraft.Core.Install;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using Microsoft.Win32;

namespace InkCraft.Core.Tests;

[TestClass]
public class InstallerCliIntegrationTests
{
    private string _tempDir = string.Empty;
    private string _testRegSubKey = string.Empty;

    [TestInitialize]
    public void Setup()
    {
        var token = Guid.NewGuid().ToString("N");
        _tempDir = Path.Combine(Path.GetTempPath(), "InkCraft_Int_" + token, "测试用户");
        Directory.CreateDirectory(_tempDir);
        _testRegSubKey = $@"Software\InkCraftTest_{token}\Excel\Options";
    }

    [TestCleanup]
    public void Cleanup()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(Path.GetDirectoryName(_tempDir)!, true);
        }

        var rootPart = _testRegSubKey.Split('\\')[0] + "\\" + _testRegSubKey.Split('\\')[1];
        try { Registry.CurrentUser.DeleteSubKeyTree(rootPart, throwOnMissingSubKey: false); } catch { /* ignore */ }
    }

    [TestMethod]
    public void ExcelInstallAndUninstall_PreservesExistingFormulaUdfOpenKey_OnIsolatedRegistry()
    {
        using (var key = Registry.CurrentUser.CreateSubKey(_testRegSubKey))
        {
            key!.SetValue("OPEN", "/A \"FormulaUDF.UDF\"", RegistryValueKind.String);
        }

        var manifestPath = Path.Combine(_tempDir, "install-manifest.json");
        var xll64Path = Path.Combine(_tempDir, "InkCraft-AddIn64.xll");
        File.WriteAllText(xll64Path, "dummy");

        var svc = new InstallerTransactionService(runningHostsProvider: () => Array.Empty<string>());
        var installRes = svc.InstallExcel(
            optionsSubKey: _testRegSubKey,
            xllPath: xll64Path,
            detectedExcelVersion: "16.0",
            detectedBitness: PeBitness.X64,
            excelExePath: @"C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE",
            manifestPath: manifestPath,
            appVersion: "0.1.0-poc1");

        Assert.IsTrue(installRes.Success, installRes.Message);

        using (var key = Registry.CurrentUser.OpenSubKey(_testRegSubKey))
        {
            Assert.AreEqual("/A \"FormulaUDF.UDF\"", key!.GetValue("OPEN"));
            Assert.AreEqual($"\"{xll64Path}\"", key.GetValue("OPEN1"));
        }

        var uninstallRes = svc.UninstallExcel(_testRegSubKey, manifestPath);
        Assert.IsTrue(uninstallRes.Success, uninstallRes.Message);

        using (var key = Registry.CurrentUser.OpenSubKey(_testRegSubKey))
        {
            Assert.AreEqual("/A \"FormulaUDF.UDF\"", key!.GetValue("OPEN"));
            Assert.IsNull(key.GetValue("OPEN1"));
        }
    }

    [TestMethod]
    public void UninstallExcel_RefusesToModifyRegistry_WhenManifestCorrupted()
    {
        using (var key = Registry.CurrentUser.CreateSubKey(_testRegSubKey))
        {
            key!.SetValue("OPEN", "/A \"FormulaUDF.UDF\"", RegistryValueKind.String);
            key.SetValue("OPEN1", "\"C:\\Some\\InkCraft-AddIn64.xll\"", RegistryValueKind.String);
        }

        var manifestPath = Path.Combine(_tempDir, "install-manifest.json");
        File.WriteAllText(manifestPath, "{ broken json");

        var svc = new InstallerTransactionService(runningHostsProvider: () => Array.Empty<string>());
        var res = svc.UninstallExcel(_testRegSubKey, manifestPath);

        Assert.IsFalse(res.Success);
        Assert.IsTrue(res.RequiresManualRepair);

        using (var key = Registry.CurrentUser.OpenSubKey(_testRegSubKey))
        {
            Assert.AreEqual("\"C:\\Some\\InkCraft-AddIn64.xll\"", key!.GetValue("OPEN1"));
        }
    }

    [TestMethod]
    public void WpsInstallAndUninstall_CreatesUtf8NoBomPublishXmlWithChinesePathAndPreservesOtherPlugins()
    {
        var publishXmlPath = Path.Combine(_tempDir, "jsaddons", "publish.xml");
        Directory.CreateDirectory(Path.GetDirectoryName(publishXmlPath)!);
        File.WriteAllText(
            publishXmlPath,
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n<jsplugins>\n  <jsplugin name=\"OtherAddin\" type=\"et\" url=\"http://127.0.0.1:9000/\" version=\"1.0\"/>\n</jsplugins>\n",
            new UTF8Encoding(false));

        var wpsDir = Path.Combine(_tempDir, "wps");
        Directory.CreateDirectory(wpsDir);
        File.WriteAllText(Path.Combine(wpsDir, "ribbon.xml"), "<customUI/>");
        File.WriteAllText(Path.Combine(wpsDir, "index.html"), "<html/>");

        var manifestPath = Path.Combine(_tempDir, "install-manifest.json");
        var svc = new InstallerTransactionService(runningHostsProvider: () => Array.Empty<string>());

        var installRes = svc.InstallWps(publishXmlPath, wpsDir, manifestPath, "0.1.0-poc1", overrideUrl: null);
        Assert.IsTrue(installRes.Success, installRes.Message);

        var deployedAddonDir = Path.Combine(Path.GetDirectoryName(publishXmlPath)!, "InkCraft_0.1.0");
        Assert.IsTrue(File.Exists(Path.Combine(deployedAddonDir, "ribbon.xml")), "WPS offline bundle must be deployed to jsaddons/<name>_<version>/");

        var bytes = File.ReadAllBytes(publishXmlPath);
        Assert.IsFalse(bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF, "publish.xml must not have UTF-8 BOM.");
        var xml = Encoding.UTF8.GetString(bytes);
        Assert.IsTrue(xml.Contains("name=\"OtherAddin\""));
        Assert.IsTrue(xml.Contains("name=\"InkCraft\""));
        Assert.IsTrue(xml.Contains("enable=\"true\""), "publish.xml entry must set enable=\"true\".");
        Assert.IsTrue(xml.Contains("version=\"0.1.0\""), "WPS version must normalize prerelease suffix to SemVer 0.1.0.");
        Assert.IsTrue(xml.Contains("%E6%B5%8B%E8%AF%95%E7%94%A8%E6%88%B7"), "Chinese path must be URI-encoded.");

        var uninstallRes = svc.UninstallWps(publishXmlPath, manifestPath);
        Assert.IsTrue(uninstallRes.Success, uninstallRes.Message);

        var xmlAfter = File.ReadAllText(publishXmlPath, Encoding.UTF8);
        Assert.IsTrue(xmlAfter.Contains("name=\"OtherAddin\""));
        Assert.IsFalse(xmlAfter.Contains("name=\"InkCraft\""));
        Assert.IsFalse(Directory.Exists(deployedAddonDir), "Uninstall must clean up deployed jsaddons/<name>_<version> folder.");
    }

    [TestMethod]
    public void InstallExcel_RefusesWhenHostProcessIsRunning()
    {
        var svc = new InstallerTransactionService(runningHostsProvider: () => new[] { "EXCEL" });
        var res = svc.InstallExcel(
            _testRegSubKey,
            Path.Combine(_tempDir, "InkCraft-AddIn64.xll"),
            "16.0",
            PeBitness.X64,
            @"C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE",
            Path.Combine(_tempDir, "install-manifest.json"),
            "0.1.0-poc1");

        Assert.IsFalse(res.Success);
        Assert.IsTrue(res.Message.Contains("EXCEL"));
    }
}
