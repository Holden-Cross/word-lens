using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void CursorSvgTests(string previewPath = null) {
            var sheet = new DrawingVisual();
            using (var drawing = sheet.RenderOpen()) {
                drawing.DrawRectangle(new SolidColorBrush(Color.FromRgb(55, 57, 61)), null, new Rect(0, 0, 288, 192));
                drawing.DrawRectangle(Brushes.WhiteSmoke, null, new Rect(0, 192, 288, 192));
                int row = 0;
                foreach (string name in new[] { "grab", "grabbing" }) {
                    string resource = "WordLens.Viewer.Assets.Cursor." + name + ".svg";
                    using (var stream = typeof(ViewerWindow).Assembly.GetManifestResourceStream(resource))
                    using (var reader = new StreamReader(stream)) {
                        Check(reader.ReadToEnd().Contains(name == "grab" ? "icon-tabler-hand-stop" : "icon-tabler-hand-grab"),
                            "Cursor resource has correct hand gesture: " + name);
                    }
                    int column = 0;
                    foreach (int size in new[] { 32, 48, 64 }) {
                        var bitmap = GrabCursors.Render(name, size);
                        byte[] pixels = new byte[size * size * 4];
                        bitmap.CopyPixels(pixels, size * 4, 0);
                        bool white = false, black = false, neutral = true, padded = true;
                        for (int y = 0; y < size; y++) {
                            for (int x = 0; x < size; x++) {
                                int offset = (y * size + x) * 4;
                                byte alpha = pixels[offset + 3];
                                if (alpha == 0) {
                                    continue;
                                }
                                white |= alpha == 255 && pixels[offset] == 255 && pixels[offset + 1] == 255 && pixels[offset + 2] == 255;
                                black |= alpha == 255 && pixels[offset] == 0 && pixels[offset + 1] == 0 && pixels[offset + 2] == 0;
                                neutral &= pixels[offset] == pixels[offset + 1] && pixels[offset] == pixels[offset + 2];
                                padded &= x >= size / 8 && y >= size / 8 && x < size * 7 / 8 && y < size * 7 / 8;
                            }
                        }
                        int palm = ((size * 18 / 32) * size + size * 16 / 32) * 4;
                        Check(white && black && neutral && padded && pixels[palm] == 255 && pixels[palm + 3] == 255 && pixels[3] == 0,
                            "Compact SVG cursor has black outline, opaque white palm and transparent exterior: " + name + " " + size);
                        drawing.DrawImage(bitmap, new Rect(column * 96 + (96 - size) / 2, row * 96 + (96 - size) / 2, size, size));
                        drawing.DrawImage(bitmap, new Rect(column * 96 + (96 - size) / 2, 192 + row * 96 + (96 - size) / 2, size, size));
                        column++;
                    }
                    row++;
                }
            }
            if (previewPath != null) {
                var bitmap = new RenderTargetBitmap(288, 384, 96, 96, PixelFormats.Pbgra32);
                bitmap.Render(sheet);
                var encoder = new PngBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(bitmap));
                using (var stream = File.Create(previewPath)) {
                    encoder.Save(stream);
                }
            }
        }

        private static void PointerInteractionTests() {
            CursorSvgTests();
            var window = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"));
            const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
            var type = typeof(ViewerWindow);
            var canvas = (Grid)type.GetField("canvas", flags).GetValue(window);
            var picture = (Border)type.GetField("picture", flags).GetValue(window);
            var hit = type.GetMethod("IsPictureAt", flags);
            var press = type.GetMethod("PressCanvas", flags);
            var end = type.GetMethod("EndDrag", flags);
            try {
                window.Show();
                // Process initial window/input messages before simulating pointer interactions.
                PumpViewer(100);
                window.UpdateLayout();
                var bitmap = BitmapSource.Create(100, 80, 96, 96, PixelFormats.Bgra32, null, new byte[32000], 400);
                bitmap.Freeze();
                window.SetImage(bitmap);
                window.UpdateLayout();
                type.GetMethod("ResetPictureEntrance", flags).Invoke(window, null);
                foreach (double dpi in new[] { 1.0, 1.5, 2.0 }) {
                    type.GetField("dpiX", flags).SetValue(window, dpi);
                    type.GetField("dpiY", flags).SetValue(window, dpi);
                    for (int rotation = 0; rotation < 4; rotation++) {
                        window.State.Reset(100, 80, canvas.ActualWidth * dpi, canvas.ActualHeight * dpi);
                        window.State.Zoom(1, 0, 0);
                        for (int n = 0; n < rotation; n++) {
                            window.State.Rotate(1);
                        }
                        window.State.Pan(70, -40);
                        type.GetMethod("ApplyTransform", flags).Invoke(window, null);
                        window.UpdateLayout();
                        foreach (var local in new[] { new Point(50, 40), new Point(0, 0), new Point(100, 80), new Point(-1, 40), new Point(50, 81) }) {
                            var point = picture.TranslatePoint(local, canvas);
                            bool expected = local.X >= 0 && local.X <= 100 && local.Y >= 0 && local.Y <= 80;
                            Check((bool)hit.Invoke(window, new object[] { point }) == expected,
                                "Pointer rectangle including transparency DPI=" + dpi + " rotation=" + rotation + " local=" + local);
                        }
                    }
                }
                type.GetMethod("CreateTransition", flags).Invoke(window, new object[] { new Point(150, 120), 0.5, 30.0, 1.0 });
                window.UpdateLayout();
                var animated = (Border)type.GetField("transitionPicture", flags).GetValue(window);
                Check((bool)hit.Invoke(window, new object[] { animated.TranslatePoint(new Point(animated.ActualWidth / 2, animated.ActualHeight / 2), canvas) }),
                    "Entrance hit uses animated image center");
                Check(!(bool)hit.Invoke(window, new object[] { animated.TranslatePoint(new Point(-20, -20), canvas) }),
                    "Entrance hit excludes animated image exterior");
                type.GetMethod("ResetPictureEntrance", flags).Invoke(window, null);

                var button = FindVisual<Button>(window, "ZoomInButton");
                button.RaiseEvent(new MouseButtonEventArgs(Mouse.PrimaryDevice, 0, MouseButton.Left) { RoutedEvent = Mouse.MouseDownEvent });
                Check(!window.IsClosing, "Control press does not close preview");
                button.ReleaseMouseCapture();
                window.UpdateLayout();
                Check(window.IsLoaded && window.IsVisible && canvas.IsVisible && canvas.IsEnabled,
                    "Pointer test window and canvas are ready");
                var pressPoint = picture.TranslatePoint(new Point(50, 40), canvas);
                Check((bool)hit.Invoke(window, new object[] { pressPoint }), "Image press hits picture center");
                press.Invoke(window, new object[] { pressPoint });
                Check(!window.IsClosing && canvas.IsMouseCaptured && canvas.Cursor == GrabCursors.Grabbing && canvas.ForceCursor,
                    "Image press captures mouse with grabbing cursor: closing=" + window.IsClosing + " captured=" + canvas.IsMouseCaptured + " force=" + canvas.ForceCursor + " dragging=" + type.GetField("dragging", flags).GetValue(window) +
                    " active=" + window.IsActive + " loaded=" + window.IsLoaded + " canvasVisible=" + canvas.IsVisible + " canvasEnabled=" + canvas.IsEnabled + " captureOwner=" + Mouse.Captured);
                canvas.RaiseEvent(new MouseEventArgs(Mouse.PrimaryDevice, 0) { RoutedEvent = Mouse.MouseMoveEvent });
                Check(canvas.IsMouseCaptured && (bool)type.GetField("dragging", flags).GetValue(window),
                    "Drag remains captured when pointer moves outside image");
                end.Invoke(window, null);
                Check(!canvas.IsMouseCaptured && !canvas.ForceCursor && canvas.ReadLocalValue(FrameworkElement.CursorProperty) == DependencyProperty.UnsetValue && !window.IsClosing,
                    "Release restores cursor without closing");
                press.Invoke(window, new object[] { new Point(-1000, -1000) });
                Check(window.IsClosing && !canvas.IsMouseCaptured && !(bool)type.GetField("dragging", flags).GetValue(window),
                    "Background press closes without beginning drag");
            }
            finally { window.CloseImmediately(); }
        }
    }
}