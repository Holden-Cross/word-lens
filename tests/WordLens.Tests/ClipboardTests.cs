using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media.Imaging;
using WordLens.Core;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static T ReadClipboardWithRetry<T>(Func<T> read) {
            for (int attempt = 1; ; attempt++) {
                try {
                    return read();
                }
                catch (COMException ex) when (ex.HResult == unchecked((int)0x800401D0) && attempt < 10) {
                    Thread.Sleep(1000);
                }
            }
        }
        private static void ClipboardReadRetryTests() {
            int attempts = 0;
            int result = ReadClipboardWithRetry(() => {
                if (++attempts < 3) {
                    throw new COMException("Clipboard busy", unchecked((int)0x800401D0));
                }
                return 42;
            });
            Check(result == 42 && attempts == 3, "Clipboard read retries transient open failures and returns success");

            attempts = 0;
            var busy = new COMException("Clipboard busy", unchecked((int)0x800401D0));
            Exception failure = null;
            try {
                ReadClipboardWithRetry<bool>(() => { attempts++; throw busy; });
            }
            catch (Exception ex) { failure = ex; }
            Check(attempts == 10 && ReferenceEquals(failure, busy), "Clipboard read stops after ten attempts and preserves original exception");

            foreach (var error in new Exception[] { new COMException("Other COM error", unchecked((int)0x80004005)), new InvalidOperationException("Invalid clipboard data") }) {
                attempts = 0;
                failure = null;
                try {
                    ReadClipboardWithRetry<bool>(() => { attempts++; throw error; });
                }
                catch (Exception ex) { failure = ex; }
                Check(attempts == 1 && ReferenceEquals(failure, error), "Clipboard read does not retry other errors: " + error.GetType().Name);
            }
        }
        private static byte[] ImagePixels(BitmapSource bitmap) {
            var converted = new FormatConvertedBitmap(bitmap, System.Windows.Media.PixelFormats.Bgra32, null, 0);
            var pixels = new byte[converted.PixelWidth * converted.PixelHeight * 4];
            converted.CopyPixels(pixels, converted.PixelWidth * 4, 0);
            return pixels;
        }
        private static void CheckClipboardImage(BitmapSource expected, string name) {
            // Reacquire the OLE object on every attempt; delayed reads can fail even after format discovery.
            // Keep assertions outside the retry so missing formats and pixel mismatches fail immediately.
            var result = ReadClipboardWithRetry(() => {
                var data = Clipboard.GetDataObject();
                bool formats = data != null && data.GetDataPresent("PNG", false) && data.GetDataPresent(DataFormats.Bitmap, false);
                if (!formats) {
                    return Tuple.Create(false, false, false);
                }
                bool pngMatches;
                using (var png = (Stream)data.GetData("PNG", false)) {
                    var decoded = BitmapDecoder.Create(png, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad).Frames[0];
                    pngMatches = decoded.PixelWidth == expected.PixelWidth && decoded.PixelHeight == expected.PixelHeight && ImagePixels(decoded).SequenceEqual(ImagePixels(expected));
                }
                var bitmap = (BitmapSource)data.GetData(DataFormats.Bitmap, false);
                return Tuple.Create(true, pngMatches, bitmap.PixelWidth == expected.PixelWidth && bitmap.PixelHeight == expected.PixelHeight);
            });
            Check(result.Item1, name + " exposes PNG and standard bitmap");
            Check(result.Item2, name + " retains expected crop pixels and alpha");
            Check(result.Item3, name + " bitmap retains crop dimensions");
        }
        private static void ClipboardProbe() {
            var pixels = new byte[24 * 16 * 4];
            for (int i = 0; i < pixels.Length; i += 4) {
                pixels[i] = (byte)(i % 251);
                pixels[i + 1] = 70;
                pixels[i + 2] = 110;
                pixels[i + 3] = (byte)(i % 3 == 0 ? 0 : 128);
            }
            var bitmap = BitmapSource.Create(24, 16, 96, 96, System.Windows.Media.PixelFormats.Bgra32, null, pixels, 96);
            var encoder = new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(bitmap));
            byte[] bytes;
            using (var stream = new MemoryStream()) {
                encoder.Save(stream);
                bytes = stream.ToArray();
            }
            var snapshot = new ImageSnapshot(Guid.NewGuid(), "copy-test", bytes, "image/png", new Crop(25000, 25000, 25000, 25000));
            var expected = ImagePipeline.Decode(snapshot, CancellationToken.None);
            using (var content = ClipboardService.Prepare(snapshot, CancellationToken.None)) {
                var decoded = BitmapDecoder.Create(content.Png, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.OnLoad).Frames[0];
                Check(decoded.PixelWidth == 12 && decoded.PixelHeight == 8 && ImagePixels(decoded).SequenceEqual(ImagePixels(expected)), "Clipboard PNG retains crop pixels and alpha");
                Check(content.Bitmap.IsFrozen && ImagePixels(content.Bitmap).SequenceEqual(ImagePixels(expected)), "Clipboard bitmap is frozen and matches PNG");
            }
            bool cancelled = false;
            try {
                using (ClipboardService.Prepare(snapshot, new CancellationToken(true))) {
                }
            }
            catch (OperationCanceledException) { cancelled = true; }
            Check(cancelled, "Cancelled clipboard preparation aborts");

            var window = new ViewerWindow(IntPtr.Zero, System.Globalization.CultureInfo.GetCultureInfo("en"));
            try {
                window.Show();
                window.SetImage(expected);
                window.SetIndex(0, 2, false);
                window.UpdateLayout();
                var copy = FindVisual<Button>(window, "CopyButton");
                var notice = typeof(ViewerWindow).GetField("noticeKey", BindingFlags.NonPublic | BindingFlags.Instance);
                var copying = typeof(ViewerWindow).GetField("copying", BindingFlags.NonPublic | BindingFlags.Instance);
                window.State.Rotate(1);
                window.State.Zoom(1, 0, 0);
                window.State.Pan(10, 5);
                window.CopyRequested += () => window.CopySnapshot(snapshot);
                uint beforeCopy = GetClipboardSequenceNumber();
                copy.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                Check(!copy.IsEnabled && (bool)copying.GetValue(window), "Copy disables repeated submission while preparing");
                window.SetIndex(0, 3, false);
                Check(!copy.IsEnabled, "Index publication keeps active copy disabled");
                // A second direct request must not replace the original snapshot.
                var invalid = new ImageSnapshot(Guid.NewGuid(), "invalid", new byte[] { 1 }, "image/png", Crop.None);
                window.CopySnapshot(invalid);
                window.SetLoading();
                window.SetIndex(1, 3, false);
                window.SetImage(bitmap);
                WaitUntil(() => !(bool)copying.GetValue(window));
                Check(notice.GetValue(window) == null && copy.IsEnabled, "Copy succeeds silently across navigation and restores button");
                Check(GetClipboardSequenceNumber() != beforeCopy, "Copy writes new clipboard content across navigation");
                CheckClipboardImage(expected, "Clipboard fixes clicked crop and excludes preview transforms:");
                window.CopySnapshot(invalid);
                WaitUntil(() => !(bool)copying.GetValue(window));
                Check((string)notice.GetValue(window) == "CopyFailed" && copy.IsEnabled, "Copy preparation failure reports error and allows retry");
                using (var ready = new ManualResetEventSlim())
                using (var release = new ManualResetEventSlim()) {
                    bool locked = false;
                    var holder = new Thread(() => {
                        locked = OpenClipboard(IntPtr.Zero);
                        ready.Set();
                        try {
                            release.Wait();
                        }
                        finally {
                            if (locked) {
                                CloseClipboard();
                            }
                        }
                    });
                    holder.Start();
                    ready.Wait();
                    try {
                        Check(locked, "Test holds clipboard on another thread");
                        window.CopySnapshot(snapshot);
                        WaitUntil(() => !(bool)copying.GetValue(window));
                        Check((string)notice.GetValue(window) == "CopyFailed" && copy.IsEnabled, "Occupied clipboard reports failure and restores copy button");
                    }
                    finally { release.Set(); holder.Join(); }
                }
                uint beforeRetry = GetClipboardSequenceNumber();
                window.CopySnapshot(snapshot);
                WaitUntil(() => !(bool)copying.GetValue(window));
                Check(notice.GetValue(window) == null && copy.IsEnabled, "Copy retry clears failure notice and restores button");
                Check(GetClipboardSequenceNumber() != beforeRetry, "Copy retry writes new content after clipboard is released");
                CheckClipboardImage(expected, "Copy retry:");
                window.CopySnapshot(snapshot);
                window.Close();
                uint sequence = GetClipboardSequenceNumber();
                WaitUntil(() => !(bool)copying.GetValue(window));
                Check(GetClipboardSequenceNumber() == sequence, "Closing cancels pending clipboard write");
                bool persistent = ReadClipboardWithRetry(() => {
                    var data = Clipboard.GetDataObject();
                    return Clipboard.ContainsImage() && data != null && data.GetDataPresent("PNG", false);
                });
                Check(persistent, "Persistent clipboard remains available after preview closes");
                CheckClipboardImage(expected, "Clipboard after preview closes:");
            }
            finally { window.CloseImmediately(); }
        }
        [System.Runtime.InteropServices.DllImport("user32.dll")] private static extern bool OpenClipboard(IntPtr owner);
        [System.Runtime.InteropServices.DllImport("user32.dll")] private static extern bool CloseClipboard();
    }
}