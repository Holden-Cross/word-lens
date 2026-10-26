using System;
using System.Globalization;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void WheelZoomTests() {
            var window = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"));
            const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
            var type = typeof(ViewerWindow);
            var wheel = type.GetMethod("ZoomAtPointer", flags);
            var apply = type.GetMethod("ApplyTransform", flags);
            var canvas = (Grid)type.GetField("canvas", flags).GetValue(window);
            var picture = (Border)type.GetField("picture", flags).GetValue(window);
            try {
                window.Show();
                window.UpdateLayout();
                // All pixels are transparent: hit testing must use the rectangle, not alpha.
                var bitmap = BitmapSource.Create(100, 80, 96, 96, PixelFormats.Bgra32, null, new byte[32000], 400);
                bitmap.Freeze();
                window.SetImage(bitmap);
                window.UpdateLayout();
                type.GetMethod("ResetPictureEntrance", flags).Invoke(window, null);
                foreach (double dpi in new[] { 1.0, 1.5, 2.0 }) {
                    type.GetField("dpiX", flags).SetValue(window, dpi);
                    type.GetField("dpiY", flags).SetValue(window, dpi);
                    for (int rotation = 0; rotation < 4; rotation++) {
                        foreach (double steps in new[] { 1.0, -1.0, 0.25 }) {
                            foreach (var local in new[] { new Point(70, 30), new Point(0, 40), new Point(100, 40), new Point(50, 0), new Point(50, 80), new Point(-10, 40), new Point(110, 40), new Point(50, -10), new Point(50, 90) }) {
                                window.State.Reset(100, 80, canvas.ActualWidth * dpi, canvas.ActualHeight * dpi);
                                for (int n = 0; n < rotation; n++) {
                                    window.State.Rotate(1);
                                }

                                window.State.Pan(100, -70);
                                apply.Invoke(window, null);
                                window.UpdateLayout();
                                var pointer = picture.TranslatePoint(local, canvas);
                                double x = window.State.X, y = window.State.Y;
                                wheel.Invoke(window, new object[] { steps, pointer });
                                bool inside = local.X >= 0 && local.X <= 100 && local.Y >= 0 && local.Y <= 80;
                                var after = picture.TranslatePoint(local, canvas);
                                bool anchored = inside ? Math.Abs(after.X - pointer.X) < 1e-6 && Math.Abs(after.Y - pointer.Y) < 1e-6
                                    : Math.Abs(window.State.X - x) < 1e-6 && Math.Abs(window.State.Y - y) < 1e-6;
                                Check(anchored && Math.Abs(window.State.Scale - Math.Pow(1.2, steps)) < 1e-6 && !window.State.IsFit,
                                    "Wheel anchor DPI=" + dpi + " rotation=" + rotation * 90 + " steps=" + steps + " point=" + local);
                            }
                        }
                    }
                }
                foreach (double initialScale in new[] { 0.6, 1.8 }) {
                    foreach (var local in new[] { new Point(70, 30), new Point(0, 40), new Point(100, 40), new Point(50, 0), new Point(50, 80), new Point(-10, 40) }) {
                        window.State.ActualSize();
                        window.State.Zoom(Math.Log(initialScale) / Math.Log(1.2), 0, 0);
                        window.State.Pan(100, -70);
                        apply.Invoke(window, null);
                        var pointer = picture.TranslatePoint(local, canvas);
                        double x = window.State.X, y = window.State.Y;
                        wheel.Invoke(window, new object[] { 1.0, pointer });
                        var after = picture.TranslatePoint(local, canvas);
                        Check(local.X >= 0 ? Math.Abs(after.X - pointer.X) < 1e-6 && Math.Abs(after.Y - pointer.Y) < 1e-6
                            : window.State.X == x && window.State.Y == y,
                            "Wheel hit rectangle at scale=" + initialScale + " point=" + local);
                    }
                }
                window.State.ActualSize();
                window.State.Pan(100, -70);
                apply.Invoke(window, null);
                var animatedOutside = picture.TranslatePoint(new Point(50, 90), canvas);
                double animatedX = window.State.X, animatedY = window.State.Y;
                wheel.Invoke(window, new object[] { 1.0, animatedOutside });
                Check(window.State.X == animatedX && window.State.Y == animatedY,
                    "Wheel outside rectangle uses image center");
                // Exercise the real routed handler and the toolbar's input isolation.
                var args = new MouseWheelEventArgs(Mouse.PrimaryDevice, 0, 120) { RoutedEvent = Mouse.MouseWheelEvent };
                canvas.RaiseEvent(args);
                Check(args.Handled, "Canvas consumes wheel event");
                double scale = window.State.Scale;
                var button = FindVisual<Button>(window, "ZoomInButton");
                var blocked = new MouseWheelEventArgs(Mouse.PrimaryDevice, 0, 120) { RoutedEvent = Mouse.PreviewMouseWheelEvent };
                button.RaiseEvent(blocked);
                Check(blocked.Handled && window.State.Scale == scale, "Toolbar blocks wheel zoom");
                wheel.Invoke(window, new object[] { 100.0, new Point(-1000, -1000) });
                Check(window.State.Scale == 16 && !window.State.CanZoomIn, "Wheel maximum scale");
                window.State.Pan(1e9, -1e9);
                apply.Invoke(window, null);
                wheel.Invoke(window, new object[] { -100.0, new Point(-1000, -1000) });
                Check(window.State.Scale == .01 && !window.State.CanZoomOut &&
                    Math.Abs(window.State.X) < (window.State.ViewWidth + window.State.Height * window.State.Scale) / 2 &&
                    Math.Abs(window.State.Y) < (window.State.ViewHeight + window.State.Width * window.State.Scale) / 2,
                    "Wheel minimum scale retains visible image");
            }
            finally { window.CloseImmediately(); }
        }
    }
}