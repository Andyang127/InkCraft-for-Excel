using System;
using System.IO;

namespace InkCraft.Core.Install;

public enum PeBitness
{
    Unknown = 0,
    X86 = 32,
    X64 = 64
}

public static class PeBitnessDetector
{
    private const ushort ImageFileMachineI386 = 0x014C;
    private const ushort ImageFileMachineAmd64 = 0x8664;

    public static PeBitness DetectFromFile(string exePath)
    {
        if (string.IsNullOrWhiteSpace(exePath) || !File.Exists(exePath))
        {
            return PeBitness.Unknown;
        }

        using var fs = new FileStream(exePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        return DetectFromStream(fs);
    }

    public static PeBitness DetectFromStream(Stream stream)
    {
        if (stream == null || !stream.CanSeek || stream.Length < 0x40)
        {
            return PeBitness.Unknown;
        }

        stream.Seek(0, SeekOrigin.Begin);
        using var reader = new BinaryReader(stream, System.Text.Encoding.ASCII, leaveOpen: true);

        var m = reader.ReadByte();
        var z = reader.ReadByte();
        if (m != (byte)'M' || z != (byte)'Z')
        {
            return PeBitness.Unknown;
        }

        stream.Seek(0x3C, SeekOrigin.Begin);
        var peHeaderOffset = reader.ReadInt32();
        if (peHeaderOffset < 0 || peHeaderOffset > stream.Length - 6)
        {
            return PeBitness.Unknown;
        }

        stream.Seek(peHeaderOffset, SeekOrigin.Begin);
        var sig0 = reader.ReadByte();
        var sig1 = reader.ReadByte();
        var sig2 = reader.ReadByte();
        var sig3 = reader.ReadByte();
        if (sig0 != (byte)'P' || sig1 != (byte)'E' || sig2 != 0 || sig3 != 0)
        {
            return PeBitness.Unknown;
        }

        var machine = reader.ReadUInt16();
        return machine switch
        {
            ImageFileMachineI386 => PeBitness.X86,
            ImageFileMachineAmd64 => PeBitness.X64,
            _ => PeBitness.Unknown
        };
    }
}
