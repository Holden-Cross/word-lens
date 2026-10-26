using SharpVectors.Converters;
using SharpVectors.Renderers.Wpf;
using System;
using System.IO;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace WordLens.Viewer {
    // WPF has no built-in open/closed grab hands. Supply DPI-scaled CUR images
    // from embedded SVGs, keeping the hotspot at the same palm position.
    internal static class GrabCursors {
        internal static readonly Cursor Grab = Create("grab");
        internal static readonly Cursor Grabbing = Create("grabbing");

        private static DrawingGroup Load(string name) {
            string resource = "WordLens.Viewer.Assets.Cursor." + name + ".svg";
            using (var stream = typeof(GrabCursors).Assembly.GetManifestResourceStream(resource)) {
                if (stream == null) {
                    throw new InvalidOperationException("Missing cursor SVG: " + resource);
                }
                using (var text = new StreamReader(stream))
                using (var svg = new StringReader(text.ReadToEnd()))
                using (var reader = new FileSvgReader(new WpfDrawingSettings { IncludeRuntime = false, TextAsGeometry = true })) {
                    var drawing = reader.Read(svg);
                    if (drawing == null || drawing.Bounds.IsEmpty) {
                        throw new InvalidOperationException("Empty cursor SVG: " + name);
                    }
                    drawing.Freeze();
                    return drawing;
                }
            }
        }

        internal static BitmapSource Render(string name, int size) => Render(Load(name), size);

        private static BitmapSource Render(DrawingGroup source, int size) {
            var visual = new DrawingVisual();
            using (var drawing = visual.RenderOpen()) {
                // Center a 24px SVG in a 32px canvas at 100% DPI; scale both
                // padding and content with DPI, without normalizing painted bounds.
                drawing.PushTransform(new MatrixTransform(size / 32.0, 0, 0, size / 32.0, size / 8.0, size / 8.0));
                drawing.DrawDrawing(source);
                drawing.Pop();
            }
            var bitmap = new RenderTargetBitmap(size, size, 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(visual);
            bitmap.Freeze();
            return bitmap;
        }

        private static Cursor Create(string name) {
            var source = Load(name);
            using (var stream = new MemoryStream())
            using (var writer = new BinaryWriter(stream)) {
                int[] sizes = { 32, 48, 64 };
                writer.Write((ushort)0);
                writer.Write((ushort)2); // CUR
                writer.Write((ushort)sizes.Length);
                int offset = 6 + 16 * sizes.Length;
                foreach (int size in sizes) {
                    int length = 40 + size * size * 4 + ((size + 31) / 32) * 4 * size;
                    writer.Write((byte)size);
                    writer.Write((byte)size);
                    writer.Write((ushort)0);
                    writer.Write((ushort)(16 * size / 32));
                    writer.Write((ushort)(18 * size / 32)); // SVG palm (12,14) plus 4px padding
                    writer.Write(length);
                    writer.Write(offset);
                    offset += length;
                }
                foreach (int size in sizes) {
                    var bitmap = Render(source, size);
                    var converted = new FormatConvertedBitmap(bitmap, PixelFormats.Bgra32, null, 0);
                    byte[] pixels = new byte[size * size * 4];
                    converted.CopyPixels(pixels, size * 4, 0);
                    writer.Write(40); // BITMAPINFOHEADER, bottom-up XOR + AND planes
                    writer.Write(size);
                    writer.Write(size * 2);
                    writer.Write((ushort)1);
                    writer.Write((ushort)32);
                    writer.Write(new byte[24]);
                    for (int y = size - 1; y >= 0; y--) {
                        writer.Write(pixels, y * size * 4, size * 4);
                    }
                    int maskStride = ((size + 31) / 32) * 4;
                    for (int y = size - 1; y >= 0; y--) {
                        var mask = new byte[maskStride];
                        for (int x = 0; x < size; x++) {
                            if (pixels[(y * size + x) * 4 + 3] == 0) {
                                mask[x / 8] |= (byte)(0x80 >> (x % 8));
                            }
                        }
                        writer.Write(mask);
                    }
                }
                stream.Position = 0;
                return new Cursor(stream, true);
            }
        }
    }
}