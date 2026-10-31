using System;
using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Animation;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void SaveIndexLoaderPreview(Image loader) {
            string path = Environment.GetEnvironmentVariable("WORDLENS_LOADER_PREVIEW");
            if (string.IsNullOrEmpty(path)) {
                return;
            }
            var visual = new DrawingVisual();
            using (var context = visual.RenderOpen()) {
                for (int row = 0; row < 2; row++) {
                    context.DrawRectangle(row == 0 ? Brushes.White : new SolidColorBrush(Color.FromRgb(35, 35, 35)),
                        null, new Rect(0, row * 80, 420, 80));
                    int column = 0;
                    foreach (double scale in new[] { 1.0, 1.5, 2.0 }) {
                        context.DrawImage(loader.Source, new Rect(20 + column * 130, row * 80 + 22, 16 * scale, 16 * scale));
                        column++;
                    }
                }
            }
            var bitmap = new System.Windows.Media.Imaging.RenderTargetBitmap(420, 160, 96, 96, PixelFormats.Pbgra32);
            bitmap.Render(visual);
            var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
            encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(bitmap));
            using (var output = System.IO.File.Create(path)) {
                encoder.Save(output);
            }
        }
        private static void IndexLoaderTests() {
            var factory = typeof(ViewerWindow).GetMethod("CreateLoaderAnimation",
                System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Static);
            var animation = (DoubleAnimationUsingKeyFrames)factory.Invoke(null, null);
            var clock = animation.CreateClock();
            clock.Controller.Begin();
            foreach (int milliseconds in new[] { 0, 119, 120, 239, 1320, 1439, 1440, 1560 }) {
                clock.Controller.SeekAlignedToLastTick(TimeSpan.FromMilliseconds(milliseconds), TimeSeekOrigin.BeginTime);
                double angle = animation.GetCurrentValue(0, 360, clock);
                Check(angle == ((milliseconds % 1440) / 120) * 30,
                    "Loader advances one discrete step every 120ms and loops at 1440ms: " + milliseconds);
            }
            clock.Controller.Remove();
            var window = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"));
            try {
                window.Show();
                window.UpdateLayout();
                var loader = FindVisual<Image>(window, "IndexLoader");
                var rotation = (RotateTransform)loader.RenderTransform;
                var imageLoader = FindVisual<Image>(window, "ImageLoader");
                var imageRotation = (RotateTransform)imageLoader.RenderTransform;
                Check(imageLoader.Visibility == Visibility.Visible && imageRotation.HasAnimatedProperties,
                    "Initial image loading starts the central loader");
                Check(loader.Visibility == Visibility.Collapsed && !rotation.HasAnimatedProperties,
                    "Index loader starts hidden without an animation");
                window.SetIndex(6, 182, false);
                window.UpdateLayout();
                Check(loader.Visibility == Visibility.Visible && rotation.HasAnimatedProperties &&
                    loader.Width == 16 && loader.Height == 16 && !loader.IsHitTestVisible && !loader.Focusable,
                    "Pending index shows a small noninteractive rotating loader");
                var position = (StackPanel)loader.Parent;
                var number = (TextBlock)position.Children[0];
                Check(number.Text == "7 / 182" && position.Children[1] == loader &&
                    position.HorizontalAlignment == HorizontalAlignment.Center && loader.Margin.Left == 6,
                    "Loader follows the actual position in a centered row");
                PumpViewer(200);
                double before = rotation.Angle;
                Check(before > 0 && before < 360 && before % 30 == 0, "Loader advances in discrete 30-degree steps");
                window.SetIndex(7, 183, false);
                Check(rotation.Angle == before && number.Text == "8 / 183",
                    "Index updates preserve the active rotation phase");
                SaveIndexLoaderPreview(loader);
                window.SetIndex(7, 183);
                Check(loader.Visibility == Visibility.Collapsed && !rotation.HasAnimatedProperties && rotation.Angle == 0,
                    "Completed index hides loader and removes animation");
                window.SetIndex(0, 1, false);
                Check(loader.Visibility == Visibility.Visible && rotation.HasAnimatedProperties,
                    "A new index restarts the loader");
                window.CloseImmediately();
                Check(loader.Visibility == Visibility.Collapsed && !rotation.HasAnimatedProperties,
                    "Closing stops and hides the loader");
                Check(imageLoader.Visibility == Visibility.Collapsed && !imageRotation.HasAnimatedProperties,
                    "Closing stops and hides the image loader");
                window.SetLoading();
                Check(!imageRotation.HasAnimatedProperties, "Late loading cannot restart a closed image loader");
                window.SetIndex(0, 2, false);
                Check(!rotation.HasAnimatedProperties, "Late index update cannot restart a closed loader");
            }
            finally {
                window.CloseImmediately();
            }
        }
    }
}