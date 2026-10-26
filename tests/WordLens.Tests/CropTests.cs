using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Media.Imaging;
using WordLens.Core;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void CropRegressionTests() {
            var full = Crop.None.ToPixels(101, 79);
            Check(full.X == 0 && full.Y == 0 && full.Width == 101 && full.Height == 79, "Uncropped bounds unchanged");
            var exact = new Crop(25000, 25000, 25000, 25000).ToPixels(400, 240);
            Check(exact.X == 100 && exact.Y == 60 && exact.Width == 200 && exact.Height == 120, "Exact four-edge boundaries unchanged");
            var single = new Crop(33333, 33333, 33333, 33333).ToPixels(3, 3);
            Check(single.X == 1 && single.Y == 1 && single.Width == 1 && single.Height == 1, "Single complete pixel retained");
            var large = new Crop(25000, 0, 25000, 0).ToPixels(int.MaxValue, 1);
            Check(large.X == 536870912 && large.Width == 1073741823, "Crop multiplication uses wide integers");
            Reject(() => new Crop(1, 0, 0, 0).ToPixels(1, 1), "UnsupportedCrop");
            Reject(() => new Crop(0, 1, 0, 0).ToPixels(1, 1), "UnsupportedCrop");
            Reject(() => new Crop(49999, 0, 49999, 0).ToPixels(3, 3), "UnsupportedCrop");
            Reject(() => Crop.None.ToPixels(0, 1), "InvalidSize");

            string folder = Path.Combine(Path.GetTempPath(), "WordLensCrop-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try {
                foreach (bool vertical in new[] { false, true }) {
                    using (var bitmap = new Bitmap(vertical ? 240 : 400, vertical ? 400 : 240))
                    using (var graphics = Graphics.FromImage(bitmap))
                    using (var stream = new MemoryStream()) {
                        Brush[] colors = { Brushes.Red, Brushes.LimeGreen, Brushes.DodgerBlue, Brushes.Gold };
                        for (int i = 0; i < colors.Length; i++) {
                            graphics.FillRectangle(colors[i], vertical ? 0 : i * 100, vertical ? i * 100 : 0,
                                vertical ? 240 : 100, vertical ? 100 : 240);
                        }

                        bitmap.Save(stream, ImageFormat.Png);
                        var crop = vertical ? new Crop(0, 24997, 0, 24997) : new Crop(24997, 0, 24997, 0);
                        var snapshot = new ImageSnapshot(Guid.NewGuid(), "four-colors", stream.ToArray(), "image/png", crop);
                        var decoded = ImagePipeline.Decode(snapshot, CancellationToken.None);
                        int width = vertical ? 240 : 200, height = vertical ? 200 : 240;
                        string axis = vertical ? "Vertical" : "Horizontal";
                        Check(decoded.PixelWidth == width && decoded.PixelHeight == height, axis + " quantized crop dimensions");
                        var pixels = new byte[width * height * 4];
                        decoded.CopyPixels(pixels, width * 4, 0);
                        bool correct = true;
                        for (int y = 0; y < height; y++) {
                            for (int x = 0; x < width; x++) {
                                Color expected = (vertical ? y : x) < 100 ? Color.LimeGreen : Color.DodgerBlue;
                                int offset = (y * width + x) * 4;
                                correct &= pixels[offset] == expected.B && pixels[offset + 1] == expected.G &&
                                    pixels[offset + 2] == expected.R && pixels[offset + 3] == 255;
                            }
                        }

                        Check(correct, axis + " crop contains only green and blue, including every edge pixel");
                        string path = Path.Combine(folder, axis + ".png");
                        ExportService.Save(snapshot, path, false, CancellationToken.None);
                        var exported = new BitmapImage();
                        exported.BeginInit();
                        exported.CacheOption = BitmapCacheOption.OnLoad;
                        exported.UriSource = new Uri(path);
                        exported.EndInit();
                        Check(exported.PixelWidth == width && exported.PixelHeight == height, axis + " PNG export dimensions match preview");
                        var exportedPixels = new byte[pixels.Length];
                        exported.CopyPixels(exportedPixels, width * 4, 0);
                        Check(pixels.SequenceEqual(exportedPixels), axis + " PNG export matches preview pixel for pixel");
                    }
                }
            }
            finally { Directory.Delete(folder, true); }
        }
    }
}