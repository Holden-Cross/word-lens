using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void OversizedImageViewerTests() {
            var window = new ViewerWindow(IntPtr.Zero, System.Globalization.CultureInfo.GetCultureInfo("en"));
            try {
                window.Show();
                window.Width = 800;
                window.Height = 600;
                window.UpdateLayout();
                var canvas = FindVisual<Grid>(window, "ImageCanvas");
                foreach (var size in new[] { new Size(1920, 4490), new Size(4490, 1920) }) {
                    int width = (int)size.Width, height = (int)size.Height;
                    var pixels = new byte[width * height * 4];
                    for (int y = 0; y < height; y++) {
                        for (int x = 0; x < width; x++) {
                            int offset = (y * width + x) * 4;
                            // Four distinct opaque quadrants expose cropping, stretching and centering errors.
                            pixels[offset] = (byte)(y >= height / 2 ? 255 : 0);
                            pixels[offset + 1] = (byte)(x >= width / 2 ? 255 : 0);
                            pixels[offset + 2] = (byte)(y < height / 2 ? 255 : 0);
                            pixels[offset + 3] = 255;
                        }
                    }

                    var source = BitmapSource.Create(width, height, 96, 96, PixelFormats.Bgra32, null, pixels, width * 4);
                    source.Freeze();
                    window.SetImage(source);
                    window.UpdateLayout();
                    PumpViewer(500);
                    for (int turn = 0; turn < 4; turn++) {
                        CheckImageQuadrants(window, canvas, source, "Oversized " + width + "x" + height + " rotation " + window.State.Rotation);
                        FindVisual<Button>(window, "ClockwiseButton").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        WaitUntil(() => !TransitionField<RotateTransform>(window, "pictureRotation").HasAnimatedProperties);
                        window.UpdateLayout();
                    }
                    FindVisual<Button>(window, "ActualButton").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    // Bring each end into the viewport at 100% to verify it survives layout clipping.
                    foreach (double fraction in new[] { .05, .95 }) {
                        window.State.Pan(-window.State.X - (fraction - .5) * width,
                            -window.State.Y - (fraction - .5) * height);
                        typeof(ViewerWindow).GetMethod("ApplyTransform", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic).Invoke(window, null);
                        window.UpdateLayout();
                        CheckImagePixel(canvas, canvas.ActualWidth / 2, canvas.ActualHeight / 2,
                            fraction < .5 ? new byte[] { 0, 0, 255, 255 } : new byte[] { 255, 255, 0, 255 },
                            "Actual size pan reaches image end " + fraction);
                    }
                }
            }
            finally { window.CloseImmediately(); }
        }

        private static void CheckImageQuadrants(ViewerWindow window, Grid canvas, BitmapSource source, string name) {
            double dpiX = window.State.ViewWidth / canvas.ActualWidth, dpiY = window.State.ViewHeight / canvas.ActualHeight;
            double radians = window.State.Rotation * Math.PI / 180;
            double cos = Math.Round(Math.Cos(radians)), sin = Math.Round(Math.Sin(radians));
            foreach (double fy in new[] { .05, .95 }) {
                foreach (double fx in new[] { .05, .95 }) {
                    double x = (fx - .5) * source.PixelWidth * window.State.Scale;
                    double y = (fy - .5) * source.PixelHeight * window.State.Scale;
                    CheckImagePixel(canvas, canvas.ActualWidth / 2 + (cos * x - sin * y) / dpiX,
                        canvas.ActualHeight / 2 + (sin * x + cos * y) / dpiY,
                        new byte[] { (byte)(fy > .5 ? 255 : 0), (byte)(fx > .5 ? 255 : 0), (byte)(fy < .5 ? 255 : 0), 255 }, name + " corner " + fx + "," + fy);
                }
            }
        }

        private static void CheckImagePixel(Grid canvas, double x, double y, byte[] expected, string name) {
            var render = new RenderTargetBitmap((int)Math.Ceiling(canvas.ActualWidth), (int)Math.Ceiling(canvas.ActualHeight), 96, 96, PixelFormats.Pbgra32);
            render.Render(canvas);
            var actual = new byte[4];
            render.CopyPixels(new Int32Rect((int)x, (int)y, 1, 1), actual, 4, 0);
            Check(Math.Abs(actual[0] - expected[0]) < 3 && Math.Abs(actual[1] - expected[1]) < 3 &&
                Math.Abs(actual[2] - expected[2]) < 3 && actual[3] == 255, name);
        }
    }
}