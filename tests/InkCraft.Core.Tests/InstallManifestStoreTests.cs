using System;
using System.IO;
using InkCraft.Core.Install;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class InstallManifestStoreTests
{
    private string _tempDir = string.Empty;

    [TestInitialize]
    public void Setup()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), "InkCraft_ManifestTest_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_tempDir);
    }

    [TestCleanup]
    public void Cleanup()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(_tempDir, true);
        }
    }

    [TestMethod]
    public void SaveAtomic_WritesCleanJsonAndLeavesNoTmpFile()
    {
        var path = Path.Combine(_tempDir, "张三", "install-manifest.json");
        var manifest = new InstallManifest
        {
            ManifestVersion = 1,
            AppVersion = "0.1.0-poc1",
            InstalledAt = "2026-12-25T10:35:00+08:00",
            Excel = new ExcelInstallRecord
            {
                DetectedVersion = "16.0",
                Bitness = PeBitness.X64,
                ExePath = @"C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE",
                OptionsRegPath = @"HKCU\Software\Microsoft\Office\16.0\Excel\Options",
                RegisteredXllPath = @"C:\Users\张三\AppData\Local\InkCraft\InkCraft-AddIn64.xll"
            }
        };

        InstallManifestStore.SaveAtomic(path, manifest);

        Assert.IsTrue(File.Exists(path));
        Assert.IsFalse(File.Exists(path + ".tmp"));

        var loaded = InstallManifestStore.TryLoad(path);
        Assert.AreEqual(ManifestLoadStatus.Loaded, loaded.Status);
        Assert.AreEqual("0.1.0-poc1", loaded.Manifest!.AppVersion);
        Assert.AreEqual(PeBitness.X64, loaded.Manifest.Excel!.Bitness);
    }

    [TestMethod]
    public void TryLoad_ReturnsCorrupted_OnTruncatedJson()
    {
        var path = Path.Combine(_tempDir, "install-manifest.json");
        File.WriteAllText(path, "{ \"manifestVersion\": 1, \"appVersion\": ");

        var loaded = InstallManifestStore.TryLoad(path);
        Assert.AreEqual(ManifestLoadStatus.Corrupted, loaded.Status);
        Assert.IsNull(loaded.Manifest);
        Assert.IsFalse(string.IsNullOrWhiteSpace(loaded.ErrorMessage));
    }

    [TestMethod]
    public void TryLoad_ReturnsMissing_WhenFileDoesNotExist()
    {
        var path = Path.Combine(_tempDir, "missing.json");
        var loaded = InstallManifestStore.TryLoad(path);
        Assert.AreEqual(ManifestLoadStatus.Missing, loaded.Status);
    }
}
