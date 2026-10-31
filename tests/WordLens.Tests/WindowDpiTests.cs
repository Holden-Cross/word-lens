using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using WordLens.Viewer;
using WordLens.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void WindowDpiTests() {
            var original = DpiGetThreadContext();
            int originalProcessDpi = ColdDpiAwareness();
            try {
                ViewerDpi.Configure();
                Check(AppContext.TryGetSwitch("Switch.System.Windows.DoNotScaleForDpiChanges", out bool disableScaling) && !disableScaling &&
                    AppContext.TryGetSwitch("Switch.System.Windows.DoNotUsePresentationDpiCapabilityTier2OrGreater", out bool disableV2) && !disableV2,
                    "WPF per-monitor compatibility enabled before initialization");
                using (var previewDpi = new ViewerDpi()) {
                    Check(DpiContextsEqual(DpiGetThreadContext(), new IntPtr(-4)), "Preview DPI scope uses PMv2");
                }
                Check(DpiContextsEqual(DpiGetThreadContext(), original) && ColdDpiAwareness() == originalProcessDpi,
                    "Preview DPI scope restores host thread and preserves process DPI mode");
                foreach (int awareness in new[] { -1, -2, -4 }) {
                    Check(DpiSetThreadContext(new IntPtr(awareness)) != IntPtr.Zero, "Set test DPI context " + awareness);
                    var window = DpiCreateWindow(0, "STATIC", "WordLens DPI test", unchecked((int)0x80000000),
                        awareness == -4 ? -200 : 100, awareness == -4 ? -100 : 100,
                        400, 300, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
                    Check(window != IntPtr.Zero, "Create test HWND in DPI context " + awareness);
                    try {
                        DpiSetThreadContext(new IntPtr(-4));
                        Check(DpiGetWindowRect(window, out DpiRect physical), "Read physical HWND rectangle");
                        DpiSetThreadContext(new IntPtr(-2));
                        var incoming = DpiGetThreadContext();
                        using (var scope = new WindowDpiContext(window)) {
                            Check(DpiContextsEqual(DpiGetThreadContext(), DpiGetWindowContext(window)),
                                "Scope follows current HWND context " + awareness);
                            Check(DpiGetWindowRect(window, out DpiRect logical), "Read window-context HWND rectangle");
                            var converted = WindowDpiContext.ToPhysicalBounds(window, logical.Left, logical.Top,
                                logical.Right - logical.Left, logical.Bottom - logical.Top);
                            Check(converted.HasValue && Math.Abs(converted.Value.Left - physical.Left) <= 1 &&
                                Math.Abs(converted.Value.Top - physical.Top) <= 1 &&
                                Math.Abs(converted.Value.Right - physical.Right) <= 1 &&
                                Math.Abs(converted.Value.Bottom - physical.Bottom) <= 1,
                                "Physical rectangle matches native screen coordinates " + awareness + " logical=" +
                                logical.Left + "," + logical.Top + "," + logical.Right + "," + logical.Bottom +
                                " physical=" + physical.Left + "," + physical.Top + "," + physical.Right + "," + physical.Bottom +
                                " converted=" + converted);
                            using (var nested = new WindowDpiContext(window)) {
                            }
                            Check(DpiContextsEqual(DpiGetThreadContext(), scope.WindowContext), "Nested scope restores outer context");
                        }
                        Check(DpiContextsEqual(DpiGetThreadContext(), incoming), "Scope restores incoming context " + awareness);
                        DpiEarlyReturn(window);
                        Check(DpiContextsEqual(DpiGetThreadContext(), incoming), "Early return restores context " + awareness);
                        try {
                            using (var scope = new WindowDpiContext(window)) {
                                throw new InvalidOperationException("DPI scope test");
                            }
                        }
                        catch (InvalidOperationException) { }
                        Check(DpiContextsEqual(DpiGetThreadContext(), incoming), "Exception restores context " + awareness);
                        var disposed = new WindowDpiContext(window);
                        disposed.Dispose();
                        DpiSetThreadContext(new IntPtr(-1));
                        disposed.Dispose();
                        Check(DpiContextsEqual(DpiGetThreadContext(), new IntPtr(-1)), "Repeated Dispose leaves subsequent context intact");
                        Check(!WindowDpiContext.ToPhysicalBounds(window, 0, 0, 0, 10).HasValue,
                            "Empty animation rectangle rejected");
                    }
                    finally { DpiDestroyWindow(window); }
                }
                var beforeFailure = DpiGetThreadContext();
                bool rejected = false;
                try {
                    using (var scope = new WindowDpiContext(IntPtr.Zero)) {
                    }
                }
                catch (Win32Exception) { rejected = true; }
                Check(rejected && DpiContextsEqual(beforeFailure, DpiGetThreadContext()), "Invalid HWND fails without changing thread context");
            }
            finally { DpiSetThreadContext(original); }
        }

        private static void DpiEarlyReturn(IntPtr window) {
            using (var scope = new WindowDpiContext(window)) {
                return;
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct DpiRect {
            public int Left, Top, Right, Bottom;
        }
        [DllImport("user32.dll", EntryPoint = "GetThreadDpiAwarenessContext")] private static extern IntPtr DpiGetThreadContext();
        [DllImport("user32.dll", EntryPoint = "SetThreadDpiAwarenessContext")] private static extern IntPtr DpiSetThreadContext(IntPtr context);
        [DllImport("user32.dll", EntryPoint = "GetWindowDpiAwarenessContext")] private static extern IntPtr DpiGetWindowContext(IntPtr window);
        [DllImport("user32.dll", EntryPoint = "AreDpiAwarenessContextsEqual")] private static extern bool DpiContextsEqual(IntPtr first, IntPtr second);
        [DllImport("user32.dll", EntryPoint = "CreateWindowExW", CharSet = CharSet.Unicode)]
        private static extern IntPtr DpiCreateWindow(int extendedStyle, string className, string title, int style,
            int x, int y, int width, int height, IntPtr parent, IntPtr menu, IntPtr instance, IntPtr parameter);
        [DllImport("user32.dll", EntryPoint = "DestroyWindow")] private static extern bool DpiDestroyWindow(IntPtr window);
        [DllImport("user32.dll", EntryPoint = "GetWindowRect")] private static extern bool DpiGetWindowRect(IntPtr window, out DpiRect rect);
    }
}