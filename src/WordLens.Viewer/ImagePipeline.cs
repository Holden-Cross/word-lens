using System;
using System.IO;
using System.Threading;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Core;

namespace WordLens.Viewer {
    public static class ImagePipeline {
        public static BitmapSource Decode(ImageSnapshot snapshot, CancellationToken cancellation) {
            cancellation.ThrowIfCancellationRequested();
            using (var stream = new MemoryStream(snapshot.GetBytes(), false)) {
                var decoder = BitmapDecoder.Create(stream, BitmapCreateOptions.PreservePixelFormat, BitmapCacheOption.None);
                var source = decoder.Frames[0];
                if (source.PixelWidth <= 0 || source.PixelHeight <= 0) {
                    throw new ImageReadException("InvalidSize");
                }

                int orientation = 1;
                var metadata = source.Metadata as BitmapMetadata;
                if (metadata != null) {
                    foreach (string query in new[] { "/app1/ifd/{ushort=274}", "/ifd/{ushort=274}" }) {
                        if (metadata.ContainsQuery(query)) {
                            orientation = Convert.ToInt32(metadata.GetQuery(query));
                            break;
                        }
                    }
                }
                BitmapSource oriented = source;
                Matrix matrix;
                switch (orientation) {
                    case 1:
                        matrix = Matrix.Identity;
                        break;
                    case 2:
                        matrix = new Matrix(-1, 0, 0, 1, 0, 0);
                        break;
                    case 3:
                        matrix = new Matrix(-1, 0, 0, -1, 0, 0);
                        break;
                    case 4:
                        matrix = new Matrix(1, 0, 0, -1, 0, 0);
                        break;
                    case 5:
                        matrix = new Matrix(0, 1, 1, 0, 0, 0);
                        break;
                    case 6:
                        matrix = new Matrix(0, 1, -1, 0, 0, 0);
                        break;
                    case 7:
                        matrix = new Matrix(0, -1, -1, 0, 0, 0);
                        break;
                    case 8:
                        matrix = new Matrix(0, -1, 1, 0, 0, 0);
                        break;
                    default:
                        throw new ImageReadException("UnsupportedOrientation");
                }
                if (!matrix.IsIdentity) {
                    oriented = new TransformedBitmap(source, new MatrixTransform(matrix));
                }

                cancellation.ThrowIfCancellationRequested();
                var crop = snapshot.Crop.ToPixels(oriented.PixelWidth, oriented.PixelHeight);
                var cropped = new CroppedBitmap(oriented, new Int32Rect(crop.X, crop.Y, crop.Width, crop.Height));
                var converted = new FormatConvertedBitmap(cropped, PixelFormats.Bgra32, null, 0);
                int stride = checked(crop.Width * 4);
                var pixels = new byte[checked(stride * crop.Height)];
                converted.CopyPixels(pixels, stride, 0);
                cancellation.ThrowIfCancellationRequested();
                var result = BitmapSource.Create(crop.Width, crop.Height, 96, 96, PixelFormats.Bgra32, null, pixels, stride);
                result.Freeze();
                return result;
            }
        }
    }
}