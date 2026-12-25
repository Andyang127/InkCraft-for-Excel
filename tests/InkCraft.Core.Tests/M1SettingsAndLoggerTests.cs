using System;
using System.IO;
using InkCraft.Core.Config;
using InkCraft.Core.Diagnostics;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class M1SettingsAndLoggerTests
{
    [TestMethod]
    public void SettingsStore_RoundTripsAtomicallyAndRecoversFromCorruptJson()
    {
        var dir = Path.Combine(Path.GetTempPath(), "InkCraft_Test_Settings_" + Guid.NewGuid().ToString("N"));
        try
        {
            var path = Path.Combine(dir, "settings.json");
            var store = new SettingsStore(path);

            // Missing file returns defaults
            var def = store.Load();
            Assert.AreEqual("sameSheetRight", def.DefaultAuxMode);
            Assert.AreEqual("ink_blue_orange", def.DefaultThemeId);
            Assert.AreEqual(300, def.DefaultExportDpi);
            Assert.IsFalse(def.IncludeHiddenRows);

            // Atomic save & reload
            def.DefaultAuxMode = "dedicatedSheet";
            def.DefaultThemeId = "academic_okabe";
            def.DefaultExportDpi = 600;
            def.IncludeHiddenRows = true;
            def.LogLevel = "Info";
            store.Save(def);

            Assert.IsTrue(File.Exists(path));
            Assert.IsFalse(File.Exists(path + ".tmp"));

            var reloaded = store.Load();
            Assert.AreEqual("dedicatedSheet", reloaded.DefaultAuxMode);
            Assert.AreEqual("academic_okabe", reloaded.DefaultThemeId);
            Assert.AreEqual(600, reloaded.DefaultExportDpi);
            Assert.IsTrue(reloaded.IncludeHiddenRows);

            // Corrupt JSON falls back cleanly to defaults without throwing
            File.WriteAllText(path, "{ broken_json");
            var recovered = store.Load();
            Assert.AreEqual("ink_blue_orange", recovered.DefaultThemeId);

            // ResetDefaults persists clean defaults
            var reset = store.ResetDefaults();
            Assert.AreEqual(300, reset.DefaultExportDpi);
            Assert.AreEqual(300, store.Load().DefaultExportDpi);
        }
        finally
        {
            if (Directory.Exists(dir)) Directory.Delete(dir, true);
        }
    }

    [TestMethod]
    public void RollingFileLogger_RotatesAtThresholdKeepsMax3AndRedactsUserPaths()
    {
        var dir = Path.Combine(Path.GetTempPath(), "InkCraft_Test_Logs_" + Guid.NewGuid().ToString("N"));
        try
        {
            var logPath = Path.Combine(dir, "inkcraft.log");
            var logger = new RollingFileLogger(logPath, maxBytes: 512, maxArchives: 3, minLevel: InkCraftLogLevel.Info);

            var userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            var userLeaf = Path.GetFileName(userProfile.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
            for (var i = 0; i < 30; i++)
            {
                logger.Error($"Failed reading {Path.Combine(userProfile, "Documents", $"secret_{i}.xlsx")} with payload {new string('X', 80)}");
            }

            Assert.IsTrue(File.Exists(logPath));
            Assert.IsTrue(File.Exists(logPath + ".1"));
            Assert.IsFalse(File.Exists(logPath + ".4"), "Must keep at most 3 rotated archives");

            var lastRedacted = logger.ReadLastErrorRedacted();
            Assert.IsFalse(string.IsNullOrEmpty(lastRedacted));
            if (!string.IsNullOrEmpty(userLeaf))
            {
                Assert.IsFalse(lastRedacted.Contains(userLeaf), "Diagnostics must redact OS username from paths");
            }
        }
        finally
        {
            if (Directory.Exists(dir)) Directory.Delete(dir, true);
        }
    }
}
