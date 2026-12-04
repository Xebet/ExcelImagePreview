using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;

namespace ExcelImagePreview.Interop;

internal static class NativeMethods
{
    internal delegate IntPtr MouseProc(int code, IntPtr wParam, IntPtr lParam);

    internal const int WhMouse = 7;
    internal const int HcAction = 0;

    internal const int WmLButtonDown = 0x0201;
    internal const int WmLButtonUp = 0x0202;
    internal const int WmLButtonDblClk = 0x0203;

    internal const uint GaRoot = 2;

    internal const int SmCxDoubleClk = 36;
    internal const int SmCyDoubleClk = 37;

    internal const uint MonitorDefaultToNearest = 2;
    internal const int MdtEffectiveDpi = 0;
    internal const int LogPixelsX = 88;
    internal const int LogPixelsY = 90;

    internal const uint SwpNoZOrder = 0x0004;
    internal const uint SwpNoActivate = 0x0010;
    internal const uint SwpShowWindow = 0x0040;
    internal const int DwmwaExtendedFrameBounds = 9;

    internal static readonly IntPtr HwndTopMost = new IntPtr(-1);

    [StructLayout(LayoutKind.Sequential)]
    internal struct POINT
    {
        public int X;
        public int Y;
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct RECT
    {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    [StructLayout(LayoutKind.Sequential)]
    internal struct MouseHookStructEx
    {
        public POINT Point;
        public IntPtr WindowHandle;
        public uint HitTestCode;
        public IntPtr ExtraInfo;
        public uint MouseData;
    }

    [DllImport("user32.dll", SetLastError = true)]
    internal static extern IntPtr SetWindowsHookEx(
        int hookType,
        MouseProc callback,
        IntPtr moduleHandle,
        uint threadId);

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool UnhookWindowsHookEx(IntPtr hookHandle);

    [DllImport("user32.dll")]
    internal static extern IntPtr CallNextHookEx(
        IntPtr hookHandle,
        int code,
        IntPtr wParam,
        IntPtr lParam);

    [DllImport("kernel32.dll")]
    internal static extern uint GetCurrentThreadId();

    [DllImport("kernel32.dll")]
    private static extern ulong GetTickCount64();

    internal static long GetMonotonicTimestampMs() => unchecked((long)GetTickCount64());

    [DllImport("user32.dll")]
    internal static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll")]
    internal static extern IntPtr GetFocus();

    [DllImport("user32.dll")]
    internal static extern IntPtr WindowFromPoint(POINT point);

    [DllImport("user32.dll")]
    internal static extern IntPtr GetAncestor(IntPtr windowHandle, uint flags);

    [DllImport("user32.dll")]
    internal static extern IntPtr GetParent(IntPtr windowHandle);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    internal static extern int GetClassName(IntPtr windowHandle, StringBuilder className, int maxCount);

    [DllImport("user32.dll")]
    internal static extern uint GetWindowThreadProcessId(IntPtr windowHandle, out uint processId);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool IsWindowEnabled(IntPtr windowHandle);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool SetForegroundWindow(IntPtr windowHandle);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool IsWindow(IntPtr windowHandle);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool IsZoomed(IntPtr windowHandle);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool IsIconic(IntPtr windowHandle);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetWindowRect(IntPtr windowHandle, out RECT rect);

    [DllImport("dwmapi.dll")]
    private static extern int DwmGetWindowAttribute(
        IntPtr windowHandle,
        int attribute,
        out RECT rect,
        int sizeInBytes);

    [DllImport("user32.dll")]
    internal static extern uint GetDoubleClickTime();

    [DllImport("user32.dll")]
    internal static extern int GetSystemMetrics(int index);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool GetCursorPos(out POINT point);

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    internal static extern bool SetWindowPos(
        IntPtr windowHandle,
        IntPtr insertAfterHandle,
        int x,
        int y,
        int width,
        int height,
        uint flags);

    [DllImport("user32.dll")]
    internal static extern IntPtr MonitorFromPoint(POINT point, uint flags);

    [DllImport("shcore.dll")]
    private static extern int GetDpiForMonitor(
        IntPtr monitorHandle,
        int dpiType,
        out uint dpiX,
        out uint dpiY);

    [DllImport("user32.dll")]
    private static extern IntPtr GetDC(IntPtr windowHandle);

    [DllImport("user32.dll")]
    private static extern int ReleaseDC(IntPtr windowHandle, IntPtr deviceContext);

    [DllImport("gdi32.dll")]
    private static extern int GetDeviceCaps(IntPtr deviceContext, int index);

    internal static bool TryGetVisibleWindowBounds(IntPtr windowHandle, out Rectangle bounds, out bool isMaximized)
    {
        bounds = Rectangle.Empty;
        isMaximized = false;

        if (windowHandle == IntPtr.Zero || !IsWindow(windowHandle) || IsIconic(windowHandle))
        {
            return false;
        }

        isMaximized = IsZoomed(windowHandle);

        RECT rect;
        var gotBounds = false;
        try
        {
            gotBounds = DwmGetWindowAttribute(
                windowHandle,
                DwmwaExtendedFrameBounds,
                out rect,
                Marshal.SizeOf<RECT>()) == 0;
        }
        catch (DllNotFoundException)
        {
            rect = default;
        }
        catch (EntryPointNotFoundException)
        {
            rect = default;
        }

        if (!gotBounds && !GetWindowRect(windowHandle, out rect))
        {
            return false;
        }

        var raw = Rectangle.FromLTRB(rect.Left, rect.Top, rect.Right, rect.Bottom);
        var clampArea = isMaximized
            ? System.Windows.Forms.Screen.FromHandle(windowHandle).Bounds
            : System.Windows.Forms.SystemInformation.VirtualScreen;

        var clamped = Rectangle.Intersect(raw, clampArea);
        if (clamped.Width < 120 || clamped.Height < 120)
        {
            return false;
        }

        bounds = clamped;
        return true;
    }

    internal static (double ScaleX, double ScaleY) GetMonitorDpiScale(Rectangle monitorBounds)
    {
        try
        {
            var center = new POINT
            {
                X = monitorBounds.Left + (monitorBounds.Width / 2),
                Y = monitorBounds.Top + (monitorBounds.Height / 2)
            };
            var hMonitor = MonitorFromPoint(center, MonitorDefaultToNearest);
            if (hMonitor != IntPtr.Zero &&
                GetDpiForMonitor(hMonitor, MdtEffectiveDpi, out var dpiX, out var dpiY) == 0 &&
                dpiX > 0 &&
                dpiY > 0)
            {
                return (dpiX / 96.0, dpiY / 96.0);
            }
        }
        catch (DllNotFoundException)
        {
        }
        catch (EntryPointNotFoundException)
        {
        }

        return GetSystemDpiScaleFallback();
    }

    private static (double ScaleX, double ScaleY) GetSystemDpiScaleFallback()
    {
        var hdc = IntPtr.Zero;
        try
        {
            hdc = GetDC(IntPtr.Zero);
            if (hdc != IntPtr.Zero)
            {
                var dpiX = GetDeviceCaps(hdc, LogPixelsX);
                var dpiY = GetDeviceCaps(hdc, LogPixelsY);
                if (dpiX > 0 && dpiY > 0)
                {
                    return (dpiX / 96.0, dpiY / 96.0);
                }
            }
        }
        catch
        {
        }
        finally
        {
            if (hdc != IntPtr.Zero)
            {
                ReleaseDC(IntPtr.Zero, hdc);
            }
        }

        return (1.0, 1.0);
    }
}
