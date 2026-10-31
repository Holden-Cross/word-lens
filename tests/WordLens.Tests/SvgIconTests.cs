using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static readonly string[] iconNames = { "refresh", "x", "language", "brand-github", "chevron-left", "chevron-right", "minus", "plus", "arrows-maximize", "zoom-reset", "rotate", "rotate-clockwise", "download", "copy", "loader", "focus-2" };

        private static void SvgIconTests(string previewPath = null) {
            var sheet = new DrawingVisual();
            using (var context = sheet.RenderOpen()) {
                context.DrawRectangle(new SolidColorBrush(Color.FromRgb(55, 57, 61)), null, new Rect(0, 0, iconNames.Length * 64, 9 * 64));
                int row = 0;
                foreach (double size in new[] { 16.0, 20.0, 24.0 }) {
                    foreach (double scale in new[] { 1.0, 1.5, 2.0 }) {
                        for (int column = 0; column < iconNames.Length; column++) {
                            string name = iconNames[column];
                            var image = TablerIcons.Create(name, size);
                            var source = image.Source as DrawingImage;
                            Check(source != null && source.IsFrozen && source.Width == 24 && source.Height == 24 &&
                                ReferenceEquals(source, TablerIcons.Create(name, size).Source), "Embedded SVG is vector, cached, and preserves viewBox: " + name);
                            Check(!image.IsHitTestVisible && !image.Focusable, "SVG leaves input on button: " + name);
                            image.Measure(new Size(size, size));
                            image.Arrange(new Rect(0, 0, size, size));
                            int pixels = (int)(size * scale);
                            var bitmap = new RenderTargetBitmap(pixels, pixels, 96 * scale, 96 * scale, PixelFormats.Pbgra32);
                            bitmap.Render(image);
                            var data = new byte[pixels * pixels * 4];
                            bitmap.CopyPixels(data, pixels * 4, 0);
                            bool painted = false, white = true, clearEdges = true, darkPixel = false, brightPixel = false;
                            for (int y = 0; y < pixels; y++) {
                                for (int x = 0; x < pixels; x++) {
                                    int offset = (y * pixels + x) * 4;
                                    byte alpha = data[offset + 3];
                                    if (alpha == 0) {
                                        continue;
                                    }
                                    painted = true;
                                    darkPixel |= alpha > 200 && data[offset] < 90;
                                    brightPixel |= alpha > 200 && data[offset] > 180;
                                    white &= data[offset] == alpha && data[offset + 1] == alpha && data[offset + 2] == alpha;
                                    clearEdges &= x > 0 && y > 0 && x < pixels - 1 && y < pixels - 1;
                                }
                            }

                            Check(painted && clearEdges && (name == "loader" ? darkPixel && brightPixel : white),
                                "SVG paints expected colors without clipping: " + name + " " + size + " at " + scale * 100 + "%");
                            double extent = size * scale;
                            context.DrawImage(source, new Rect(column * 64 + (64 - extent) / 2, row * 64 + (64 - extent) / 2, extent, extent));
                        }
                        row++;
                    }
                }
            }
            if (previewPath != null) {
                var bitmap = new RenderTargetBitmap(iconNames.Length * 64, 9 * 64, 96, 96, PixelFormats.Pbgra32);
                bitmap.Render(sheet);
                var encoder = new PngBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(bitmap));
                using (var output = File.Create(previewPath)) {
                    encoder.Save(output);
                }
            }
        }

        private static void CheckViewerSvgButtons(ViewerWindow window) {
            string[] keys = { "Retry", "Close", "Language", "Repository", "Previous", "Next", "ToolbarPrevious", "ToolbarNext", "ZoomOut", "ZoomIn", "Fit", "Actual", "Counterclockwise", "Clockwise", "Save", "Copy" };
            string[] expected = { "refresh", "x", "language", "brand-github", "chevron-left", "chevron-right", "chevron-left", "chevron-right", "minus", "plus", "arrows-maximize", "zoom-reset", "rotate", "rotate-clockwise", "download", "copy" };
            for (int i = 0; i < keys.Length; i++) {
                string key = keys[i];
                var button = FindVisual<Button>(window, key + "Button");
                var icon = button.Content as Image;
                Check(icon != null && icon.Source is DrawingImage && icon.Width == (button.Width == 44 ? 24 : 20) &&
                    !icon.IsHitTestVisible && !icon.Focusable && ReferenceEquals(icon.Source, TablerIcons.Create(expected[i], icon.Width).Source),
                    "Viewer uses expected correctly sized SVG: " + key);
            }
            Check(ReferenceEquals(((Image)FindVisual<Button>(window, "PreviousButton").Content).Source,
                ((Image)FindVisual<Button>(window, "ToolbarPreviousButton").Content).Source), "Navigation buttons share cached SVG");
        }
    }
}