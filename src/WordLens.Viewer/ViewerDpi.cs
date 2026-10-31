using System;
using System.ComponentModel;
using System.Runtime.InteropServices;

namespace WordLens.Viewer {
    // These switches belong to WordLens's AppDomain. Never change the host
    // process's DPI mode or write WINWORD.EXE.config from an add-in.
    internal sealed class ViewerDpi : IDisposable {
        private IntPtr previous;
        static ViewerDpi() {
            AppContext.SetSwitch("Switch.System.Windows.DoNotScaleForDpiChanges", false);
            AppContext.SetSwitch("Switch.System.Windows.DoNotUsePresentationDpiCapabilityTier2OrGreater", false);
        }

        internal static void Configure() {
        }

        internal ViewerDpi() {
            previous = SetThreadDpiAwarenessContext(new IntPtr(-4)); // Per-Monitor V2.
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

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
    }
}