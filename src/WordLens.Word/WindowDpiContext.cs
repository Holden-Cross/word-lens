using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Windows;

namespace WordLens.Word {
    // Synchronous, thread-local scope. Office can call add-ins in a different DPI
    // context from the source HWND, especially after moving between monitors.
    internal sealed class WindowDpiContext : IDisposable {
        private IntPtr previous;
        internal IntPtr WindowContext {
            get;
        }
        internal IntPtr PreviousContext => previous;

        internal WindowDpiContext(IntPtr window) {
            WindowContext = GetWindowDpiAwarenessContext(window);
            if (WindowContext == IntPtr.Zero) {
                throw new Win32Exception(Marshal.GetLastWin32Error());
            }
            previous = SetThreadDpiAwarenessContext(WindowContext);
            if (previous == IntPtr.Zero) {
                throw new Win32Exception(Marshal.GetLastWin32Error());
            }
        }

        public void Dispose() {
            if (previous != IntPtr.Zero) {
                SetThreadDpiAwarenessContext(previous);
                previous = IntPtr.Zero;
            }
        }

        // Convert both corners through the HWND's transform, including its screen
        // origin. Multiplying desktop coordinates by a DPI ratio breaks left/top monitors.
        internal static Rect? ToPhysicalBounds(IntPtr window, int left, int top, int width, int height) {
            if (width <= 0 || height <= 0 || (long)left + width > int.MaxValue || (long)top + height > int.MaxValue) {
                return null;
            }
            var start = new NativePoint { X = left, Y = top };
            var end = new NativePoint { X = left + width, Y = top + height };
            if (!LogicalToPhysicalPointForPerMonitorDPI(window, ref start) ||
                !LogicalToPhysicalPointForPerMonitorDPI(window, ref end) || end.X <= start.X || end.Y <= start.Y) {
                return null;
            }
            return new Rect(start.X, start.Y, (double)end.X - start.X, (double)end.Y - start.Y);
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct NativePoint {
            public int X, Y;
        }
        [DllImport("user32.dll", SetLastError = true)] private static extern IntPtr GetWindowDpiAwarenessContext(IntPtr window);
        [DllImport("user32.dll", SetLastError = true)] private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
        [DllImport("user32.dll")] private static extern bool LogicalToPhysicalPointForPerMonitorDPI(IntPtr window, ref NativePoint point);
    }
}