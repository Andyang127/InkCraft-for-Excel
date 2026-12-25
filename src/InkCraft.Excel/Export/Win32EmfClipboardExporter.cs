using System;
using System.Collections.Specialized;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace InkCraft.Excel.Export;

/// <summary>
/// Extracts lossless CF_ENHMETAFILE bytes placed on the clipboard by Excel CopyPicture(xlScreen, xlPicture),
/// while backing up and restoring multi-format user clipboard payloads (Text, RTF, HTML, Image, FileDrop)
/// inside a guaranteed finally block.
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

    private static DataObject? SnapshotClipboard()
    {
        try
        {
            var data = new DataObject();
            var hasAny = false;
            if (Clipboard.ContainsText(TextDataFormat.UnicodeText))
            {
                data.SetText(Clipboard.GetText(TextDataFormat.UnicodeText), TextDataFormat.UnicodeText);
                hasAny = true;
            }
            if (Clipboard.ContainsText(TextDataFormat.Rtf))
            {
                data.SetText(Clipboard.GetText(TextDataFormat.Rtf), TextDataFormat.Rtf);
                hasAny = true;
            }
            if (Clipboard.ContainsText(TextDataFormat.Html))
            {
                data.SetText(Clipboard.GetText(TextDataFormat.Html), TextDataFormat.Html);
                hasAny = true;
            }
            if (Clipboard.ContainsFileDropList())
            {
                var files = Clipboard.GetFileDropList();
                var copy = new StringCollection();
                foreach (string? f in files) if (f != null) copy.Add(f);
                if (copy.Count > 0)
                {
                    data.SetFileDropList(copy);
                    hasAny = true;
                }
            }
            if (Clipboard.ContainsImage())
            {
                using var img = Clipboard.GetImage();
                if (img != null)
                {
                    data.SetImage(new Bitmap(img));
                    hasAny = true;
                }
            }
            return hasAny ? data : null;
        }
        catch
        {
            return null;
        }
    }

    public static byte[] CaptureEmfBytesFromCopyPicture(Action invokeCopyPicture)
    {
        var priorSnapshot = SnapshotClipboard();

        try
        {
            invokeCopyPicture();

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
            if (priorSnapshot != null)
            {
                try { Clipboard.SetDataObject(priorSnapshot, true, 5, 40); } catch { /* ignore */ }
            }
        }
    }

    public static byte[] CaptureChartObjectEmf(dynamic chartObject) =>
        CaptureEmfBytesFromCopyPicture(() => chartObject.CopyPicture(XlScreen, XlPicture));

    public static byte[] CaptureRangeEmf(dynamic rangeObj) =>
        CaptureEmfBytesFromCopyPicture(() => rangeObj.CopyPicture(XlScreen, XlPicture));
}
