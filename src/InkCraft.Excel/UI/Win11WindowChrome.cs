using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media.Imaging;
using System.Windows.Shell;
using ExcelDna.Integration;

namespace InkCraft.Excel.UI;

/// <summary>
/// Applies frameless Windows 11 WinUI 3 chrome (WindowStyle=None + WindowChrome + DWM native rounded corners)
/// without AllowsTransparency, preserving hardware acceleration, native drop shadows, and Win10 fallback.
/// </summary>
public static class Win11WindowChrome
{
    private const int DwmwaWindowCornerPreference = 33;
    private const int DwmwaBorderColor = 34;
    private const int DwmwcpRound = 2;
    private const int BorderColorBgr = 0x00E3D8CF; // #CFD8E3 in COLORREF (0x00BBGGRR)

    [DllImport("dwmapi.dll", PreserveSig = true)]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

    public static void Apply(Window window, bool resizable = false, bool closeOnEscape = true, bool attachExcelOwner = true)
    {
        if (window == null) throw new ArgumentNullException(nameof(window));

        window.WindowStyle = WindowStyle.None;
        window.ResizeMode = resizable ? ResizeMode.CanResize : ResizeMode.NoResize;
        window.UseLayoutRounding = true;
        window.SnapsToDevicePixels = true;

        var chrome = new WindowChrome
        {
            CaptionHeight = 38,
            CornerRadius = new CornerRadius(8),
            GlassFrameThickness = new Thickness(1),
            ResizeBorderThickness = resizable ? new Thickness(6) : new Thickness(0),
            UseAeroCaptionButtons = false
        };
        WindowChrome.SetWindowChrome(window, chrome);

        var brandIcon = LoadEmbeddedImage("brand_logo.png");
        if (brandIcon != null)
        {
            try { window.Icon = brandIcon; } catch { /* ignore */ }
        }

        if (attachExcelOwner)
        {
            TryAttachExcelOwner(window);
        }

        window.SourceInitialized += (_, _) => ApplyDwmAttributes(window);

        if (closeOnEscape)
        {
            window.PreviewKeyDown += (_, e) =>
            {
                if (e.Key == Key.Escape)
                {
                    e.Handled = true;
                    try { window.Close(); } catch { /* ignore */ }
                }
            };
        }
    }

    public static void TryAttachExcelOwner(Window window)
    {
        try
        {
            var excelHwnd = ExcelDnaUtil.WindowHandle;
            if (excelHwnd != IntPtr.Zero)
            {
                var helper = new WindowInteropHelper(window) { Owner = excelHwnd };
                _ = helper.Owner;
                window.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            }
        }
        catch
        {
            // Safe fallback when invoked outside live Excel host (e.g. headless render / tests)
        }
    }

    public static void ApplyDwmAttributes(Window window)
    {
        try
        {
            var hwnd = new WindowInteropHelper(window).Handle;
            if (hwnd == IntPtr.Zero) return;

            var cornerPref = DwmwcpRound;
            var hrCorner = DwmSetWindowAttribute(hwnd, DwmwaWindowCornerPreference, ref cornerPref, sizeof(int));

            var borderColor = BorderColorBgr;
            var hrBorder = DwmSetWindowAttribute(hwnd, DwmwaBorderColor, ref borderColor, sizeof(int));

            // On Windows 11 where DWM natively clips rounded corners and draws a crisp 1px border,
            // remove the redundant XAML root border stroke to avoid double-layered window edges.
            if (hrCorner == 0 && hrBorder == 0 && window.Content is System.Windows.Controls.Border rootBorder)
            {
                rootBorder.BorderThickness = new Thickness(0);
                rootBorder.CornerRadius = new CornerRadius(0);
            }
        }
        catch
        {
            // Windows 10 or older DWM builds ignore attributes 33/34 cleanly
        }
    }

    public static BitmapImage? LoadEmbeddedImage(string fileName)
    {
        try
        {
            var asm = Assembly.GetExecutingAssembly();
            using var stream = asm.GetManifestResourceStream($"InkCraft.Excel.Icons.{fileName}");
            if (stream == null) return null;
            var bmp = new BitmapImage();
            bmp.BeginInit();
            bmp.CacheOption = BitmapCacheOption.OnLoad;
            bmp.StreamSource = stream;
            bmp.EndInit();
            bmp.Freeze();
            return bmp;
        }
        catch
        {
            return null;
        }
    }
}
