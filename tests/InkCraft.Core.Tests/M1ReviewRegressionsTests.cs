using System;
using System.Linq;
using InkCraft.Core.Charts;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class M1ReviewRegressionsTests
{
    [TestMethod]
    public void Critical3_SpcConstantDecimal01_ProducesZeroOutliersAndExactCenterLine()
    {
        // IEEE 754: (0.1 + 0.1 + 0.1) / 3 == 0.10000000000000002 > 0.1
        var pts = new[]
        {
            new SpcPointInput { Label = "1", Value = 0.1 },
            new SpcPointInput { Label = "2", Value = 0.1 },
            new SpcPointInput { Label = "3", Value = 0.1 }
        };

        var imr = SpcCalculator.Calculate(pts, new SpcOptions { Mode = SpcMode.Imr });
        Assert.IsTrue(imr.Success);
        Assert.AreEqual(0, imr.Value!.OutlierIndices.Count, "Constant 0.1 IMR must have 0 outliers");
        Assert.IsTrue(imr.Warnings.Any(w => w.Code == "IC-W001"));
        Assert.AreEqual(0.1, imr.Value.Cl, 1e-12);
        Assert.AreEqual(0.1, imr.Value.Ucl, 1e-12);
        Assert.AreEqual(0.1, imr.Value.Lcl, 1e-12);

        var sigma = SpcCalculator.Calculate(pts, new SpcOptions { Mode = SpcMode.ThreeSigma });
        Assert.IsTrue(sigma.Success);
        Assert.AreEqual(0, sigma.Value!.OutlierIndices.Count, "Constant 0.1 ThreeSigma must have 0 outliers");
        Assert.IsTrue(sigma.Warnings.Any(w => w.Code == "IC-W001"));
    }
}
