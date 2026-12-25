using System;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace InkCraft.Excel.Export;

/// <summary>
/// Extracts lossless CF_ENHMETAFILE bytes placed on the clipboard by Excel CopyPicture(xlScreen, xlPicture),
/// while backing up and restoring the user's prior clipboard text in a guaranteed finally block.
/// </summary>
public static class Win32EmfClipboardExporter
{
    private const uint CfEnhMetaFile = 14;
    private const int XlScreen = 1;
    private const int XlPicture = -4147;

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool OpenClipboard(IntPtr hWndNewOwner);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool CloseClipboard();

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool IsClipboardFormatAvailable(uint format);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr GetClipboardData(uint uFormat);

    [DllImport("gdi32.dll", SetLastError = true)]
    private static extern uint GetEnhMetaFileBits(IntPtr hemf, uint cbBuffer, byte[]? lpbBuffer);

    public static byte[] CaptureEmfBytesFromCopyPicture(Action invokeCopyPicture)
    {
        string? priorText = null;
        try
        {
            if (Clipboard.ContainsText()) priorText = Clipboard.GetText();
        }
        catch { /* clipboard may be empty or non-text */ }

        try
        {
            invokeCopyPicture();

            // Retry OpenClipboard briefly in case clipboard manager transiently holds it
            for (var attempt = 0; attempt < 5; attempt++)
            {
                if (OpenClipboard(IntPtr.Zero))
                {
                    try
                    {
                        if (!IsClipboardFormatAvailable(CfEnhMetaFile))
                        {
                            throw new InvalidOperationException("剪贴板中未检测到 CF_ENHMETAFILE 矢量数据。");
                        }

                        var hEmf = GetClipboardData(CfEnhMetaFile);
                        if (hEmf == IntPtr.Zero)
                        {
                            throw new InvalidOperationException("无法读取剪贴板 EMF 句柄。");
                        }

                        var size = GetEnhMetaFileBits(hEmf, 0, null);
                        if (size == 0)
                        {
                            throw new InvalidOperationException("EMF 矢量字节长度为 0。");
                        }

                        var buffer = new byte[size];
                        var copied = GetEnhMetaFileBits(hEmf, size, buffer);
                        if (copied == 0)
                        {
                            throw new InvalidOperationException("复制 EMF 矢量字节失败。");
                        }
                        return buffer;
                    }
                    finally
                    {
                        CloseClipboard();
                    }
                }
                Thread.Sleep(40);
            }

            throw new InvalidOperationException("无法打开系统剪贴板以读取 EMF 矢量数据。");
        }
        finally
        {
            if (priorText != null)
            {
                try { Clipboard.SetDataObject(priorText, true, 5, 40); } catch { /* ignore */ }
            }
        }
    }

    public static byte[] CaptureChartObjectEmf(dynamic chartObject) =>
        CaptureEmfBytesFromCopyPicture(() => chartObject.CopyPicture(XlScreen, XlPicture));

    public static byte[] CaptureRangeEmf(dynamic rangeObj) =>
        CaptureEmfBytesFromCopyPicture(() => rangeObj.CopyPicture(XlScreen, XlPicture));
}
