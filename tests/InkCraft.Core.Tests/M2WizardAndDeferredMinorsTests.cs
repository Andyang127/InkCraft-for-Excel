using System;
using System.IO;
using InkCraft.Core.Charts;
using InkCraft.Core.Diagnostics;
using InkCraft.Core.Export;
using InkCraft.Core.Host;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class M2WizardAndDeferredMinorsTests
{
    [TestMethod]
    public void RollingFileLogger_FallsBackToRotatedArchive1_WhenCurrentLogHasNoError()
    {
        var tmpDir = Path.Combine(Path.GetTempPath(), $"ic_log_test_{Guid.NewGuid():N}");
        Directory.CreateDirectory(tmpDir);
        try
        {
            var logPath = Path.Combine(tmpDir, "inkcraft.log");
            var logger = new RollingFileLogger(logPath, maxBytes: 256, maxArchives: 3, minLevel: InkCraftLogLevel.Info);
            var profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            logger.Error($"CRITICAL_FAIL_BEFORE_ROTATE {Path.Combine(profile, "Desktop", "a.xlsx")}");
            // Push 3 info lines (~300 bytes > 256 maxBytes) to trigger 1 rotation so inkcraft.log has only INFO and .1 has ERROR
            for (var i = 0; i < 3; i++)
            {
                logger.Info($"Normal operational telemetry payload line number {i} padding padding padding");
            }
            Assert.IsTrue(File.Exists($"{logPath}.1"), "Expected .1 archive after rotation");
            var lastErr = logger.ReadLastErrorRedacted();
            Assert.IsTrue(lastErr.Contains("CRITICAL_FAIL_BEFORE_ROTATE"), $"Got: {lastErr}");
            Assert.IsTrue(lastErr.Contains("<USERPROFILE>"), $"Path should be redacted: {lastErr}");
        }
        finally
        {
            try { Directory.Delete(tmpDir, true); } catch { /* ignore */ }
        }
    }

    [TestMethod]
    public void QuadrantCalculator_RejectsNonFiniteCustomCrosshair_And_ExportGeometry_CapsDpiAt1200()
    {
        var pts = new[]
        {
            new QuadrantPointInput { Label = "A", X = 1, Y = 2 },
            new QuadrantPointInput { Label = "B", X = 3, Y = 4 }
        };
        var resNan = QuadrantCalculator.Calculate(pts, new QuadrantOptions
        {
            CrosshairMode = QuadrantCrosshairMode.Custom,
            CustomXCross = double.NaN,
            CustomYCross = 2.0
        });
        Assert.IsFalse(resNan.Success);
        Assert.AreEqual(ErrorCodes.InvalidNumericOrDomainValue, resNan.ErrorCode);

        var resInf = QuadrantCalculator.Calculate(pts, new QuadrantOptions
        {
            CrosshairMode = QuadrantCrosshairMode.Custom,
            CustomXCross = 1.0,
            CustomYCross = double.PositiveInfinity
        });
        Assert.IsFalse(resInf.Success);
        Assert.AreEqual(ErrorCodes.InvalidNumericOrDomainValue, resInf.ErrorCode);

        var capped = ExportGeometry.CalculatePixelSize(72.0, 72.0, 9999);
        Assert.AreEqual(1200, capped.WidthPx);
        Assert.AreEqual(1200, capped.HeightPx);
    }
}
