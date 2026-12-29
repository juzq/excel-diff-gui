using System.Runtime.InteropServices;
using System.Security;
using System.Windows;
using System.Windows.Interop;
using System.Windows.Media;
using Microsoft.Win32;

namespace ExcelDiff.App;

internal enum AppearanceMode { System, Light, Dark }

internal static class Appearance
{
    private const int UseImmersiveDarkMode = 20;
    private const int UseImmersiveDarkModeLegacy = 19;
    private const int CloakWindow = 13;
    private const int TransitionsForcedDisabled = 3;
    private const int SystemBackdropType = 38;
    private const int NoSystemBackdrop = 1;
    private const int EraseBackground = 0x0014;
    private const uint RefreshNonClientFrame = 0x0001 | 0x0002 | 0x0004 | 0x0010 | 0x0020; // SWP_FRAMECHANGED, keep geometry and activation.
    private const uint PaintNonClientFrame = 0x0001 | 0x0100 | 0x0400; // RDW_INVALIDATE, RDW_UPDATENOW, RDW_FRAME.
    private static bool? darkPalette;

    private static readonly (string Key, string Light, string Dark)[] Colors =
    [
        ("WindowBackground", "#F3F6F8", "#182226"),
        ("Surface", "#FFFFFF", "#202C32"),
        ("Sidebar", "#F5F8FA", "#1C272D"),
        ("Text", "#172B36", "#E4EDF1"),
        ("Muted", "#536977", "#A9BDC7"),
        ("Line", "#D9E2E8", "#374B55"),
        ("GridLine", "#E7EDF0", "#30424B"),
        ("Accent", "#00685E", "#82D5C4"),
        ("PrimaryText", "#FFFFFF", "#11342F"),
        ("ButtonBackground", "#FFFFFF", "#2B3A43"),
        ("ButtonBorder", "#C7D6DF", "#4A616E"),
        ("ButtonText", "#203A49", "#E4EDF1"),
        ("AlternatingRow", "#F8FAFB", "#233138"),
        ("GridHeader", "#EAF0F4", "#2A3A43"),
        ("GridHeaderText", "#263F4C", "#DCE9EE"),
        ("SelectedCellText", "#173A3A", "#EDFFFB"),
        ("TopBar", "#102C3B", "#122029"),
        ("ConflictBanner", "#FFF2DB", "#483320"),
        ("ConflictBorder", "#F2D09B", "#875B37"),
        ("ConflictText", "#6E420E", "#FFD3A0"),
        ("MineHeader", "#E0EEEF", "#253D40"),
        ("TheirsHeader", "#DDEAF3", "#263B4D"),
        ("Splitter", "#C8D6DE", "#435865"),
        ("ProgressTrack", "#DDE9E9", "#3A5059"),
        ("AddedCell", "#DCEFE5", "#214535"),
        ("DeletedCell", "#F8E2DE", "#502C30"),
        ("ChangedCell", "#FFF0CB", "#4D3D24"),
        ("ConflictCell", "#FDD8C1", "#633D29"),
        ("InvalidCell", "#EEE5F8", "#423452"),
        ("MissingCell", "#EDF2F4", "#2C3A42"),
        ("FoldBackground", "#EDF5F6", "#283D43"),
        ("DeletedText", "#A43D39", "#FFAEAA"),
        ("ModifiedText", "#70501A", "#F5C985")
    ];

    public static AppearanceMode NextMode(AppearanceMode mode)
    {
        var systemMode = SystemUsesDarkMode() ? AppearanceMode.Dark : AppearanceMode.Light;
        return mode switch
        {
            AppearanceMode.System => systemMode == AppearanceMode.Dark ? AppearanceMode.Light : AppearanceMode.Dark,
            _ when mode == systemMode => AppearanceMode.System,
            _ => systemMode
        };
    }

    public static void Apply(AppearanceMode mode)
    {
        var dark = mode == AppearanceMode.Dark || mode == AppearanceMode.System && SystemUsesDarkMode();
        if (darkPalette == dark) return;
        darkPalette = dark;
        var application = Application.Current;
#pragma warning disable WPF0001 // WPF marks changing the Fluent theme from code as experimental.
        application.ThemeMode = dark ? ThemeMode.Dark : ThemeMode.Light;
#pragma warning restore WPF0001

        foreach (var (key, light, darkColor) in Colors)
        {
            var brush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(dark ? darkColor : light));
            brush.Freeze();
            application.Resources[key] = brush;
        }

        foreach (Window window in application.Windows) UpdateWindowFrame(window);
    }

    public static void PrepareWindow(Window window, bool waitForDarkFirstFrame = false)
    {
        HwndSource? startupSource = null;
        window.SourceInitialized += (_, _) =>
        {
            if (waitForDarkFirstFrame && darkPalette == true)
            {
                var handle = new WindowInteropHelper(window).Handle;
                startupSource = HwndSource.FromHwnd(handle);
                startupSource?.AddHook(PaintStartupBackground);
                // Prevent Windows from animating a placeholder for the not-yet-painted window.
                SetWindowAttribute(handle, TransitionsForcedDisabled, 1);
                SetWindowAttribute(handle, SystemBackdropType, NoSystemBackdrop);
                SetWindowAttribute(handle, CloakWindow, 1);
            }
            UpdateWindowFrame(window);
        };

        if (waitForDarkFirstFrame) window.ContentRendered += OnFirstFrame;

        void OnFirstFrame(object? sender, EventArgs e)
        {
            window.ContentRendered -= OnFirstFrame;
            if (startupSource is not { IsDisposed: false } source) return;

            // Avoid invalidating the window surface between the first WPF paint and showing it.
            DwmFlush();
            SetWindowAttribute(source.Handle, CloakWindow, 0);
            DwmFlush();
            source.RemoveHook(PaintStartupBackground);
            SetWindowAttribute(source.Handle, TransitionsForcedDisabled, 0);
        }

        IntPtr PaintStartupBackground(IntPtr handle, int message, IntPtr deviceContext, IntPtr lParam, ref bool handled)
        {
            if (message != EraseBackground || deviceContext == IntPtr.Zero ||
                window.TryFindResource("WindowBackground") is not SolidColorBrush background ||
                !GetClientRect(handle, out var bounds)) return IntPtr.Zero;

            var color = background.Color;
            var brush = CreateSolidBrush((uint)(color.R | color.G << 8 | color.B << 16));
            if (brush == IntPtr.Zero) return IntPtr.Zero;

            try { handled = FillRect(deviceContext, ref bounds, brush) != 0; }
            finally { DeleteObject(brush); }
            return handled ? new IntPtr(1) : IntPtr.Zero;
        }
    }

    private static void UpdateWindowFrame(Window window)
    {
        var handle = new WindowInteropHelper(window).Handle;
        if (handle == IntPtr.Zero) return;

        if (window.TryFindResource("WindowBackground") is SolidColorBrush background &&
            HwndSource.FromHwnd(handle)?.CompositionTarget is { } target)
            target.BackgroundColor = background.Color;

        var dark = darkPalette == true ? 1 : 0;
        if (DwmSetWindowAttribute(handle, UseImmersiveDarkMode, ref dark, sizeof(int)) == 0 ||
            DwmSetWindowAttribute(handle, UseImmersiveDarkModeLegacy, ref dark, sizeof(int)) == 0)
        {
            SetWindowPos(handle, IntPtr.Zero, 0, 0, 0, 0, RefreshNonClientFrame);
            RedrawWindow(handle, IntPtr.Zero, IntPtr.Zero, PaintNonClientFrame);
        }
    }

    private static void SetWindowAttribute(IntPtr handle, int attribute, int value) =>
        DwmSetWindowAttribute(handle, attribute, ref value, sizeof(int));

    [DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr window, int attribute, ref int value, int size);

    [DllImport("dwmapi.dll")]
    private static extern int DwmFlush();

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool SetWindowPos(IntPtr window, IntPtr insertAfter, int x, int y, int width, int height, uint flags);

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool RedrawWindow(IntPtr window, IntPtr updateRectangle, IntPtr updateRegion, uint flags);

    [StructLayout(LayoutKind.Sequential)]
    private struct Rect { public int Left, Top, Right, Bottom; }

    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetClientRect(IntPtr window, out Rect bounds);

    [DllImport("user32.dll")]
    private static extern int FillRect(IntPtr deviceContext, ref Rect bounds, IntPtr brush);

    [DllImport("gdi32.dll")]
    private static extern IntPtr CreateSolidBrush(uint color);

    [DllImport("gdi32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DeleteObject(IntPtr handle);

    private static bool SystemUsesDarkMode()
    {
        try
        {
            return Registry.GetValue(@"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize",
                "AppsUseLightTheme", null) is 0;
        }
        catch (Exception error) when (error is SecurityException or UnauthorizedAccessException or System.IO.IOException)
        {
            return false;
        }
    }
}
