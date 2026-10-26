using System;
using System.Globalization;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void TransitionGeometryTests() {
            foreach (double dpi in new[] { 1.0, 1.5, 2.0 }) {
                var viewport = new Rect(-1920, -200, 1920, 1080);
                var target = new Rect(-1800, -120, 300, 240);
                Check(TransitionGeometry.TryMap(target, viewport, 600, 480, dpi, dpi, out Point center, out double scale) &&
                    Math.Abs(center.X * dpi + viewport.X - (target.X + target.Width / 2)) < .001 &&
                    Math.Abs(center.Y * dpi + viewport.Y - (target.Y + target.Height / 2)) < .001 && scale == .5,
                    "Transition geometry negative origin and DPI " + dpi);
            }
            var view = new Rect(0, 0, 1000, 800);
            foreach (var target in new[] { Rect.Empty, new Rect(10, 10, 0, 10), new Rect(-10, 0, 100, 80),
                new Rect(950, 10, 100, 80), new Rect(10, 10, 100, 100), new Rect(double.NaN, 0, 100, 80) }) {
                Check(!TransitionGeometry.TryMap(target, view, 100, 80, 1, 1, out _, out _),
                    "Invalid/partial/mismatched target fades " + target);
            }
            Check(TransitionGeometry.TryMap(new Rect(10, 10, 101, 80), view, 100, 80, 1, 1, out _, out _),
                "Target permits pixel rounding");
            var rotated = Read(Package(Drawing("1").Replace("<pic:spPr>", "<pic:spPr><a:xfrm rot='5400000'/>")));
            var flipped = Read(Package(Drawing("1").Replace("<pic:spPr>", "<pic:spPr><a:xfrm flipH='1'/>")));
            Check(!rotated.CanAnimateFromWord && !flipped.CanAnimateFromWord && Read(Package(Drawing("1"))).CanAnimateFromWord,
                "Word orientation metadata selects fallback without rejecting preview");
        }
        private static T TransitionField<T>(ViewerWindow window, string name) =>
            (T)typeof(ViewerWindow).GetField(name, BindingFlags.Instance | BindingFlags.NonPublic).GetValue(window);
        private static BitmapSource TransitionBitmap() {
            var pixels = new byte[200 * 160 * 4];
            for (int i = 0; i < pixels.Length; i += 4) {
                pixels[i + 1] = 180;
                pixels[i + 3] = 255;
            }
            var bitmap = BitmapSource.Create(200, 160, 96, 96, PixelFormats.Bgra32, null, pixels, 800);
            bitmap.Freeze();
            return bitmap;
        }
        private static Rect TransitionSource() {
            var screen = System.Windows.Forms.Screen.PrimaryScreen.Bounds;
            return new Rect(screen.Left + 60, screen.Top + 60, 100, 80);
        }
        private static void ApplyViewerTransform(ViewerWindow window) => typeof(ViewerWindow)
            .GetMethod("ApplyTransform", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(window, null);
        private static void CaptureTransitionFrame(ViewerWindow window, string name) {
            string directory = System.IO.Path.GetFullPath("artifacts/transition-frames");
            System.IO.Directory.CreateDirectory(directory);
            var frame = new RenderTargetBitmap((int)Math.Ceiling(window.ActualWidth), (int)Math.Ceiling(window.ActualHeight),
                96, 96, PixelFormats.Pbgra32);
            frame.Render(window);
            var encoder = new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(frame));
            using (var output = System.IO.File.Create(System.IO.Path.Combine(directory, name + ".png"))) {
                encoder.Save(output);
            }
        }
        private static void TransitionViewerTests() {
            ViewerThreadTests();
            PresentationTests();
            CloseLifecycleTests();
            TransitionGeometryTests();
            var bitmap = TransitionBitmap();
            var source = TransitionSource();
            var window = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"), source) { AnimationOverride = true };
            try {
                window.Show();
                window.UpdateLayout();
                window.SetLoading();
                window.SetImage(bitmap);
                window.UpdateLayout();
                window.UpdateLayout();
                var picture = FindVisual<Border>(window, "Picture");
                var ghost = FindVisual<Border>(window, "TransitionPicture");
                Check(ghost != null && picture.Visibility == Visibility.Hidden, "Opening uses independent image layer");
                var start = ghost.PointToScreen(new Point(ghost.ActualWidth / 2, ghost.ActualHeight / 2));
                Check(Math.Abs(start.X - source.X - source.Width / 2) < 2 && Math.Abs(start.Y - source.Y - source.Height / 2) < 2,
                    "Opening starts at source screen center actual=" + start + " expected=" + source + " size=" + ghost.ActualWidth + "," + ghost.ActualHeight);
                Check(Math.Abs(TransitionField<ScaleTransform>(window, "transitionScale").ScaleX - .5) < .01,
                    "Opening starts at source scale");
                PumpViewer(100);
                CaptureTransitionFrame(window, "opening");
                PumpViewer(400);
                Check(FindVisual<Border>(window, "TransitionPicture") == null && picture.Visibility == Visibility.Visible &&
                    window.State.Scale == 1 && window.State.X == 0, "Opening completes without changing preview state");
                var destination = new Rect(source.X + 150, source.Y + 100, 150, 120);
                int lookups = 0, starts = 0, ends = 0;
                window.CloseTargetRequested = () => { lookups++; return destination; };
                window.ClosingStarted += () => starts++;
                window.Closed += (s, e) => ends++;
                window.State.Rotate(1);
                window.State.Pan(20, 30);
                ApplyViewerTransform(window);
                window.Close();
                ghost = FindVisual<Border>(window, "TransitionPicture");
                Check(window.IsClosing && window.IsVisible && ghost != null && starts == 1, "Close starts before resource disposal");
                Check(Math.Abs(TransitionField<RotateTransform>(window, "transitionRotation").Angle - 90) < .01,
                    "Return begins at current rotation");
                var center = TransitionField<TranslateTransform>(window, "transitionCenter");
                var canvas = FindVisual<Grid>(window, "ImageCanvas");
                var expected = canvas.PointFromScreen(new Point(destination.X + destination.Width / 2, destination.Y + destination.Height / 2));
                window.Close();
                window.SetImage(bitmap);
                window.SetLoading();
                window.SetError("LoadFailed");
                Check(lookups == 1 && ReferenceEquals(ghost, FindVisual<Border>(window, "TransitionPicture")), "Repeated close and late results cannot replace exit image");
                PumpViewer(300);
                CaptureTransitionFrame(window, "returning");
                Check(Math.Abs(center.X - expected.X) < 20 && Math.Abs(center.Y - expected.Y) < 20 &&
                    Math.Abs(TransitionField<RotateTransform>(window, "transitionRotation").Angle) < 5,
                    "Return approaches freshly queried position and zero rotation");
                PumpViewer(200);
                Check(!window.IsVisible && starts == 1 && ends == 1, "Animated close completes exactly once");
            }
            finally { window.CloseImmediately(); }

            foreach (int scenario in new[] { 0, 1, 2 }) {
                var fade = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en")) { AnimationOverride = true };
                try {
                    fade.Show();
                    fade.UpdateLayout();
                    fade.SetImage(bitmap);
                    fade.UpdateLayout();
                    PumpViewer(500);
                    fade.State.Pan(30, -20);
                    fade.State.Rotate(1);
                    ApplyViewerTransform(fade);
                    fade.CloseTargetRequested = () => scenario == 0 ? null : scenario == 1 ? new Rect(-1e6, 0, 100, 80)
                        : throw new InvalidOperationException("Unavailable Word instance");
                    fade.Close();
                    var ghost = FindVisual<Border>(fade, "TransitionPicture");
                    var transform = TransitionField<TranslateTransform>(fade, "transitionCenter");
                    double x = transform.X, y = transform.Y;
                    PumpViewer(120);
                    if (scenario == 0) {
                        CaptureTransitionFrame(fade, "fallback");
                    }
                    Check(transform.X == x && transform.Y == y && ghost.Opacity < 1 &&
                        TransitionField<RotateTransform>(fade, "transitionRotation").Angle == 90,
                        "Unavailable target fades at current pose " + scenario);
                    PumpViewer(400);
                    Check(!fade.IsVisible, "Fallback closes " + scenario);
                }
                finally { fade.CloseImmediately(); }
            }
            var switched = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"), source) { AnimationOverride = true };
            try {
                switched.Show();
                switched.UpdateLayout();
                switched.SetLoading();
                switched.SetImage(bitmap);
                switched.UpdateLayout();
                PumpViewer(80);
                FindVisual<Button>(switched, "ZoomInButton").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                Check(FindVisual<Border>(switched, "TransitionPicture") == null && switched.State.Scale > 1,
                    "Input finishes entrance before applying transform");
                switched.SetLoading();
                switched.SetImage(bitmap);
                switched.UpdateLayout();
                var center = TransitionField<TranslateTransform>(switched, "transitionCenter");
                Check(Math.Abs(center.X - switched.ActualWidth / 2) < .01 && FindVisual<Border>(switched, "TransitionPicture").Opacity < .01,
                    "Navigation uses centered fade instead of initial source");
                switched.Close();
                PumpViewer(500);
                Check(!switched.IsVisible, "Close during entrance completes without stale callback");
            }
            finally { switched.CloseImmediately(); }
            foreach (bool animations in new[] { true, false }) {
                var loading = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en")) { AnimationOverride = animations };
                try {
                    loading.Show();
                    loading.UpdateLayout();
                    if (!animations) {
                        loading.SetImage(bitmap);
                        loading.UpdateLayout();
                        Check(FindVisual<Border>(loading, "TransitionPicture") == null, "Disabled animation presents final image");
                    }
                    loading.Close();
                    loading.SetImage(bitmap);
                    if (animations) {
                        PumpViewer(500);
                    }
                    Check(!loading.IsVisible, "Loading/disabled animation close rejects late image " + animations);
                }
                finally { loading.CloseImmediately(); }
            }
            var forced = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"), source) { AnimationOverride = true };
            forced.Show();
            forced.UpdateLayout();
            forced.SetImage(bitmap);
            forced.UpdateLayout();
            int forcedEnds = 0;
            forced.Closed += (s, e) => forcedEnds++;
            forced.Close();
            forced.CloseImmediately();
            PumpViewer(500);
            Check(!forced.IsVisible && forcedEnds == 1, "Forced close interrupts animation exactly once");

            var resized = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"), source) { AnimationOverride = true };
            try {
                resized.Show();
                resized.UpdateLayout();
                resized.SetImage(bitmap);
                resized.UpdateLayout();
                resized.Width -= 20;
                resized.UpdateLayout();
                Check(FindVisual<Border>(resized, "TransitionPicture") == null, "Resize completes opening");
                resized.CloseTargetRequested = () => source;
                resized.Close();
                resized.Width -= 20;
                resized.UpdateLayout();
                PumpViewer(500);
                Check(!resized.IsVisible, "Resize during return falls back and still closes");
            }
            finally { resized.CloseImmediately(); }
        }
    }
}