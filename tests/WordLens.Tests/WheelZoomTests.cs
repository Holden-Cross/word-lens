using System;
using System.Globalization;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void WheelZoomTests() {
            var window = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en")) { AnimationOverride = false };
            const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
            var type = typeof(ViewerWindow);
            var apply = type.GetMethod("ApplyTransform", flags);
            var canvas = (Grid)type.GetField("canvas", flags).GetValue(window);
            var picture = (Border)type.GetField("picture", flags).GetValue(window);
            MouseWheelEventArgs RaiseWheel(UIElement source, int delta) {
                var args = new MouseWheelEventArgs(Mouse.PrimaryDevice, 0, delta) { RoutedEvent = Mouse.MouseWheelEvent };
                source.RaiseEvent(args);
                return args;
            }

            try {
                window.Show();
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
                        foreach (int delta in new[] { 120, -120, 30 }) {
                            foreach (bool overPicture in new[] { true, false }) {
                                window.State.Reset(100, 80, canvas.ActualWidth * dpi, canvas.ActualHeight * dpi);
                                for (int n = 0; n < rotation; n++) {
                                    window.State.Rotate(1);
                                }

                                window.State.Pan(100, -70);
                                apply.Invoke(window, null);
                                window.UpdateLayout();
                                var center = picture.TranslatePoint(new Point(50, 40), canvas);
                                double x = window.State.X, y = window.State.Y, scaleBefore = window.State.Scale;
                                var args = RaiseWheel(overPicture ? (UIElement)picture : canvas, delta);
                                var after = picture.TranslatePoint(new Point(50, 40), canvas);
                                Check(args.Handled && window.State.X == x && window.State.Y == y && (after - center).Length < 1e-6 &&
                                    TransitionField<ScaleTransform>(window, "pictureScale").ScaleX == window.State.Scale &&
                                    Math.Abs(window.State.Scale - scaleBefore * Math.Pow(1.2, delta / 120.0)) < 1e-6 && !window.State.IsFit,
                                    "Wheel preserves image center: DPI=" + dpi + " rotation=" + rotation * 90 + " delta=" + delta + " overPicture=" + overPicture);
                            }
                        }
                    }
                }
                double scale = window.State.Scale;
                var button = FindVisual<Button>(window, "ZoomInButton");
                var blocked = new MouseWheelEventArgs(Mouse.PrimaryDevice, 0, 120) { RoutedEvent = Mouse.PreviewMouseWheelEvent };
                button.RaiseEvent(blocked);
                Check(blocked.Handled && window.State.Scale == scale, "Toolbar blocks wheel zoom");
                RaiseWheel(canvas, 12000);
                Check(window.State.Scale == 16 && !window.State.CanZoomIn, "Wheel maximum scale");
                window.State.Pan(1e9, -1e9);
                apply.Invoke(window, null);
                RaiseWheel(canvas, -12000);
                Check(window.State.Scale == .01 && !window.State.CanZoomOut &&
                    Math.Abs(window.State.X) < (window.State.ViewWidth + window.State.Height * window.State.Scale) / 2 &&
                    Math.Abs(window.State.Y) < (window.State.ViewHeight + window.State.Width * window.State.Scale) / 2,
                    "Wheel minimum scale retains visible image");
            }
            finally { window.CloseImmediately(); }
            AnimatedZoomTests();
            RotationAnimationTests();
        }

        private static void AnimatedZoomTests() {
            var window = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en")) { AnimationOverride = true };
            try {
                window.Show();
                window.UpdateLayout();
                window.SetImage(TransitionBitmap());
                window.UpdateLayout();
                WaitUntil(() => TransitionField<bool>(window, "presentationSettled"));
                var canvas = FindVisual<Grid>(window, "ImageCanvas");
                var picture = FindVisual<Border>(window, "Picture");
                var scale = TransitionField<ScaleTransform>(window, "pictureScale");
                var offset = TransitionField<TranslateTransform>(window, "pictureOffset");
                var dpiX = TransitionField<double>(window, "dpiX");
                var dpiY = TransitionField<double>(window, "dpiY");
                var localCenter = new Point(picture.ActualWidth / 2, picture.ActualHeight / 2);
                var hit = typeof(ViewerWindow).GetMethod("IsPictureAt", BindingFlags.Instance | BindingFlags.NonPublic);
                void Wheel(int delta) => canvas.RaiseEvent(new MouseWheelEventArgs(Mouse.PrimaryDevice, 0, delta) { RoutedEvent = Mouse.MouseWheelEvent });
                void Click(string name) => FindVisual<Button>(window, name + "Button").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                void FinishZoom() => WaitUntil(() => !scale.HasAnimatedProperties && !offset.HasAnimatedProperties);

                window.State.Rotate(1);
                window.State.Pan(60, -40);
                ApplyViewerTransform(window);
                var center = picture.TranslatePoint(localCenter, canvas);
                double initialScale = scale.ScaleX;
                Wheel(120);
                Check(scale.ScaleX == initialScale && window.State.Scale > initialScale && scale.HasAnimatedProperties,
                    "Wheel starts from the displayed frame and immediately updates the target");
                WaitUntil(() => scale.ScaleX > initialScale);
                double intermediate = scale.ScaleX;
                Check(intermediate < window.State.Scale && scale.ScaleY == intermediate &&
                    (picture.TranslatePoint(localCenter, canvas) - center).Length < 1e-6,
                    "Zoom shows intermediate frames around the rotated, panned center");
                var inside = picture.TranslatePoint(localCenter, canvas);
                var outside = picture.TranslatePoint(new Point(picture.ActualWidth + 1, localCenter.Y), canvas);
                Check((bool)hit.Invoke(window, new object[] { inside }) && !(bool)hit.Invoke(window, new object[] { outside }),
                    "Hit testing uses the current animated bounds");
                Wheel(30);
                Click("ZoomIn");
                var key = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window), 0, Key.Subtract) { RoutedEvent = Keyboard.PreviewKeyDownEvent };
                window.RaiseEvent(key);
                Check(key.Handled && scale.ScaleX == intermediate &&
                    Math.Abs(window.State.Scale - initialScale * Math.Pow(1.2, 1.25)) < 1e-6,
                    "Rapid wheel, toolbar and keyboard input accumulates targets without jumping");
                FinishZoom();
                Check(scale.ScaleX == window.State.Scale && scale.ScaleY == scale.ScaleX, "Zoom settles at the final accumulated target");

                Click("Fit");
                Check(window.State.IsFit && window.State.X == 0 && window.State.Y == 0 && offset.HasAnimatedProperties,
                    "Fit animates recentering from the panned image");
                FinishZoom();
                Check(offset.X == 0 && offset.Y == 0 && scale.ScaleX == window.State.Scale, "Fit settles at its centered target");
                Click("Actual");
                Check(scale.HasAnimatedProperties && window.State.Scale == 1 && !window.State.IsFit, "Actual size animates to fixed 100%");
                FinishZoom();
                Check(scale.ScaleX == 1, "Actual size settles at 100%");

                Wheel(120);
                var press = typeof(ViewerWindow).GetMethod("PressCanvas", BindingFlags.Instance | BindingFlags.NonPublic);
                press.Invoke(window, new object[] { picture.TranslatePoint(localCenter, canvas) });
                Check(!window.IsClosing && !scale.HasAnimatedProperties && scale.ScaleX == window.State.Scale,
                    "Pressing the picture to drag completes the current zoom");
                canvas.ReleaseMouseCapture();

                Wheel(120);
                window.SetLoading();
                Check(!scale.HasAnimatedProperties && !offset.HasAnimatedProperties, "Loading cancels old zoom clocks");
                window.SetImage(TransitionBitmap());
                window.UpdateLayout();
                WaitUntil(() => TransitionField<bool>(window, "presentationSettled"));
                Check(scale.ScaleX == window.State.Scale && window.State.Rotation == 0 && offset.X == 0 && offset.Y == 0,
                    "The next image uses its own initial transform");

                Click("Fit");
                window.Width = window.ActualWidth * .8;
                window.UpdateLayout();
                Check(!scale.HasAnimatedProperties && scale.ScaleX == window.State.Scale && window.State.IsFit,
                    "Viewport resize clears the zoom and recomputes fit");

                window.State.ActualSize();
                window.State.Pan(60, -40);
                ApplyViewerTransform(window);
                Click("Fit");
                WaitUntil(() => scale.ScaleX != 1);
                double exitScale = scale.ScaleX;
                var exitCenter = new Point(canvas.ActualWidth / 2 + offset.X, canvas.ActualHeight / 2 + offset.Y);
                Check(exitScale != window.State.Scale && Math.Abs(offset.X) < 60 / dpiX && Math.Abs(offset.Y) < 40 / dpiY,
                    "Fit interpolates the scale and screen position together");
                window.Close();
                var exitOffset = TransitionField<TranslateTransform>(window, "transitionCenter");
                Check(!scale.HasAnimatedProperties && TransitionField<ScaleTransform>(window, "transitionScale").ScaleX == exitScale &&
                    new Point(exitOffset.X, exitOffset.Y) == exitCenter, "Closing picks up the displayed zoom frame");
                WaitUntil(() => !window.IsVisible);
            }
            finally { window.CloseImmediately(); }
        }
    }
}