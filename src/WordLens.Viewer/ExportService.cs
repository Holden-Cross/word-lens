using System.IO;
using System.Threading;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Core;

namespace WordLens.Viewer {
    public static class ExportService {
        public static string FileName(string documentName, bool untitled, int number, bool chinese) {
            string name = untitled ? (chinese ? "未命名文档" : "Untitled") : documentName;
            foreach (char invalid in Path.GetInvalidFileNameChars()) {
                name = name.Replace(invalid, '_');
            }

            if (!untitled && name.LastIndexOf('.') > 0) {
                name = name.Substring(0, name.LastIndexOf('.'));
            }

            name = name.TrimEnd(' ', '.');
            if (name.Length == 0) {
                name = chinese ? "未命名文档" : "Untitled";
            }

            return name + (chinese ? "_图片_" : "_Image_") + number.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".png";
        }
        public static void Save(ImageSnapshot snapshot, string path, bool jpeg, CancellationToken token) {
            var source = ImagePipeline.Decode(snapshot, token);
            SaveBitmap(source, path, jpeg, token);
        }
        public static void SaveBitmap(BitmapSource source, string path, bool jpeg, CancellationToken token) {
            string full = Path.GetFullPath(path);
            token.ThrowIfCancellationRequested();
            using (var recovery = ExportRecovery.Register(full)) {
                string temporary = recovery.TemporaryPath;
                token.ThrowIfCancellationRequested();
                BitmapEncoder encoder;
                if (jpeg) {
                    // Explicit alpha compositing avoids WIC's implementation-dependent transparent fill.
                    var converted = new FormatConvertedBitmap(source, PixelFormats.Bgra32, null, 0);
                    int stride = checked(source.PixelWidth * 4);
                    var pixels = new byte[checked(stride * source.PixelHeight)];
                    converted.CopyPixels(pixels, stride, 0);
                    for (int i = 0; i < pixels.Length; i += 4) {
                        int alpha = pixels[i + 3];
                        for (int c = 0; c < 3; c++) {
                            pixels[i + c] = (byte)((pixels[i + c] * alpha + 255 * (255 - alpha) + 127) / 255);
                        }

                        pixels[i + 3] = 255;
                    }
                    source = BitmapSource.Create(source.PixelWidth, source.PixelHeight, 96, 96, PixelFormats.Bgra32, null, pixels, stride);
                    encoder = new JpegBitmapEncoder { QualityLevel = 90 };
                }
                else {
                    encoder = new PngBitmapEncoder();
                }

                encoder.Frames.Add(BitmapFrame.Create(source));
                using (var output = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None)) {
                    encoder.Save(output);
                    output.Flush(true);
                }
                token.ThrowIfCancellationRequested();
                if (File.Exists(full)) {
                    File.Replace(temporary, full, null);
                }
                else {
                    File.Move(temporary, full);
                }
            }
        }
    }
}