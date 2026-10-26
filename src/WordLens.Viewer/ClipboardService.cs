using System;
using System.IO;
using System.Threading;
using System.Windows;
using System.Windows.Media.Imaging;
using WordLens.Core;

namespace WordLens.Viewer {
    public sealed class ClipboardImage : IDisposable {
        public BitmapSource Bitmap {
            get;
        }
        public MemoryStream Png {
            get;
        }
        public DataObject Data {
            get {
                // Construct the OLE data object only on the calling STA thread.
                var data = new DataObject();
                data.SetData("PNG", Png, false);
                data.SetData(DataFormats.Bitmap, Bitmap, false);
                return data;
            }
        }
        internal ClipboardImage(BitmapSource bitmap, MemoryStream png) {
            Bitmap = bitmap;
            Png = png;
        }
        public void Dispose() => Png.Dispose();
    }

    public static class ClipboardService {
        public static ClipboardImage Prepare(ImageSnapshot snapshot, CancellationToken token) {
            var bitmap = ImagePipeline.Decode(snapshot, token);
            var png = new MemoryStream();
            try {
                var encoder = new PngBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(bitmap));
                encoder.Save(png);
                token.ThrowIfCancellationRequested();
                png.Position = 0;
                return new ClipboardImage(bitmap, png);
            }
            catch { png.Dispose(); throw; }
        }
    }
}