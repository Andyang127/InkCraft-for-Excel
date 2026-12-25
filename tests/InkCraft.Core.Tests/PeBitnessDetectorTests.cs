using System;
using System.IO;
using InkCraft.Core.Install;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace InkCraft.Core.Tests;

[TestClass]
public class PeBitnessDetectorTests
{
    private static byte[] BuildMinimalPe(ushort machine)
    {
        var buf = new byte[0x100];
        buf[0] = (byte)'M';
        buf[1] = (byte)'Z';
        // e_lfanew = 0x80 at offset 0x3C
        BitConverter.GetBytes(0x80).CopyTo(buf, 0x3C);
        // PE\0\0 signature at 0x80
        buf[0x80] = (byte)'P';
        buf[0x81] = (byte)'E';
        buf[0x82] = 0;
        buf[0x83] = 0;
        // Machine field at 0x84
        BitConverter.GetBytes(machine).CopyTo(buf, 0x84);
        return buf;
    }

    [TestMethod]
    public void DetectFromStream_ReturnsX86_ForMachine0x014C()
    {
        using var ms = new MemoryStream(BuildMinimalPe(0x014C));
        Assert.AreEqual(PeBitness.X86, PeBitnessDetector.DetectFromStream(ms));
    }

    [TestMethod]
    public void DetectFromStream_ReturnsX64_ForMachine0x8664()
    {
        using var ms = new MemoryStream(BuildMinimalPe(0x8664));
        Assert.AreEqual(PeBitness.X64, PeBitnessDetector.DetectFromStream(ms));
    }

    [TestMethod]
    public void DetectFromStream_ReturnsUnknown_ForNonPeHeader()
    {
        using var ms = new MemoryStream(new byte[] { 0x00, 0x01, 0x02, 0x03 });
        Assert.AreEqual(PeBitness.Unknown, PeBitnessDetector.DetectFromStream(ms));
    }

    [TestMethod]
    public void DetectFromFile_DetectsRealLocalExcelIfPresent()
    {
        const string excelPath = @"C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE";
        if (!File.Exists(excelPath))
        {
            Assert.Inconclusive("Excel not installed at default C2R path.");
        }

        var bitness = PeBitnessDetector.DetectFromFile(excelPath);
        Assert.AreEqual(PeBitness.X64, bitness);
    }
}
