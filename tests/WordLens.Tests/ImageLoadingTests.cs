using System;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Xml;
using WordLens.Core;
using WordLens.Viewer;
using WordLens.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void ImageLoadingRegressionTests() {
            // Just above the former 32 Mi-pixel limit; use Gray8 to keep the fixture small.
            const int width = 8192, height = 4097;
            byte[] encoded;
            using (var stream = new MemoryStream()) {
                var pixels = new byte[checked(width * height)];
                pixels[0] = 37;
                pixels[pixels.Length - 1] = 219;
                var source = BitmapSource.Create(width, height, 96, 96, PixelFormats.Gray8, null, pixels, width);
                var encoder = new PngBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(source));
                encoder.Save(stream);
                encoded = stream.ToArray();
            }
            var decoded = ImagePipeline.Decode(new ImageSnapshot(Guid.NewGuid(), "large", encoded, "image/png", Crop.None), CancellationToken.None);
            Check(decoded.PixelWidth == width && decoded.PixelHeight == height, "Image above former pixel limit loads at full resolution");
            var pixel = new byte[4];
            decoded.CopyPixels(new Int32Rect(width - 1, height - 1, 1, 1), pixel, 4, 0);
            Check(pixel[0] == 219 && pixel[1] == 219 && pixel[2] == 219 && pixel[3] == 255, "Large image retains final source pixel");

            Reject(() => Read(null), "InvalidPackage");
            var ids = typeof(WordController).Assembly.GetType("WordLens.Word.PictureSource")
                .GetMethod("Ids", BindingFlags.Static | BindingFlags.NonPublic);
            try {
                ids.Invoke(null, new object[] { null, true });
                throw new Exception("Expected invalid package");
            }
            catch (TargetInvocationException ex) { Check(ex.InnerException is ImageReadException error && error.Code == "InvalidPackage", "Picture source rejects null package"); }
            string xml = "<!DOCTYPE package [<!ENTITY example SYSTEM 'file:///not-read'>]>" + Package(Drawing("1"));
            try {
                Read(xml);
                throw new Exception("Expected DTD rejection");
            }
            catch (XmlException) { Check(true, "Flat OPC reader prohibits DTD"); }
            try {
                ids.Invoke(null, new object[] { xml, true });
                throw new Exception("Expected DTD rejection");
            }
            catch (TargetInvocationException ex) { Check(ex.InnerException is XmlException, "Picture source prohibits DTD"); }
        }
    }
}