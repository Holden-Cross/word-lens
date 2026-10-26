using System;
using System.Runtime.InteropServices;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static string lastNativeCursor;
        [StructLayout(LayoutKind.Sequential)]
        private struct CursorInfo {
            public int Size, Flags; public IntPtr Handle; public int X, Y;
        }
        [DllImport("user32.dll")] private static extern bool GetCursorInfo(ref CursorInfo info);
        [DllImport("user32.dll")] private static extern IntPtr LoadCursor(IntPtr instance, int name);
        private static void CursorState() {
            var info = new CursorInfo { Size = Marshal.SizeOf(typeof(CursorInfo)) };
            if (!GetCursorInfo(ref info)) {
                throw new System.ComponentModel.Win32Exception();
            }

            string name = "Other";
            foreach (var value in new[] { new { Id = 32512, Name = "Arrow" }, new { Id = 32649, Name = "Hand" },
                new { Id = 32646, Name = "SizeAll" }, new { Id = 32650, Name = "AppStarting" }, new { Id = 32514, Name = "Wait" } }) {
                if (info.Handle == LoadCursor(IntPtr.Zero, value.Id)) {
                    name = value.Name;
                }
            }

            string valueText = "NativeCursor=" + name + " Visible=" + (info.Flags == 1);
            if (lastNativeCursor != valueText) {
                Console.WriteLine(valueText);
            }

            lastNativeCursor = valueText;
        }
        private static void PointerProbe() {
            var window = new ViewerWindow(IntPtr.Zero, System.Globalization.CultureInfo.GetCultureInfo("en"));
            var pixels = new byte[640 * 480 * 4];
            for (int i = 0; i < pixels.Length; i += 4) {
                pixels[i] = 190;
                pixels[i + 1] = 120;
                pixels[i + 2] = 40;
                pixels[i + 3] = 255;
            }
            var bitmap = BitmapSource.Create(640, 480, 96, 96, PixelFormats.Bgra32, null, pixels, 2560);
            bitmap.Freeze();
            window.Show();
            window.SetImage(bitmap);
            window.SetIndex(0, 2);
            window.NavigateRequested += direction => { window.SetLoading(); window.SetImage(bitmap); window.SetIndex(direction > 0 ? 1 : 0, 2); };
            window.PreviewMouseMove += (s, e) => window.Dispatcher.BeginInvoke(new Action(CursorState), System.Windows.Threading.DispatcherPriority.Input);
            window.PreviewMouseLeftButtonUp += (s, e) => window.Dispatcher.BeginInvoke(new Action(CursorState), System.Windows.Threading.DispatcherPriority.ContextIdle);
            window.Closed += (s, e) => System.Windows.Threading.Dispatcher.ExitAllFrames();
            System.Windows.Threading.Dispatcher.Run();
        }
    }
}