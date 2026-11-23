using System;
using System.Globalization;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void RotationAnimationTests() {
            var window = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en")) { AnimationOverride = true };
            const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
            var type = typeof(ViewerWindow);
            var hit = type.GetMethod("IsPictureAt", flags);
            var press = type.GetMethod("PressCanvas", flags);
            var handleKey = type.GetMethod("HandleKey", flags);
            var rotation = TransitionField<RotateTransform>(window, "pictureRotation");
            var scale = TransitionField<ScaleTransform>(window, "pictureScale");
            var offset = TransitionField<TranslateTransform>(window, "pictureOffset");
            void Click(string name) => FindVisual<Button>(window, name + "Button").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            void PressRotationKey(ModifierKeys modifiers) {
                var key = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window), 0, Key.R) {
                    RoutedEvent = Keyboard.PreviewKeyDownEvent
                };
                handleKey.Invoke(window, new object[] { key, modifiers });
                Check(key.Handled, "Rotation shortcut is handled: " + modifiers);
            }
            void FinishRotation() => WaitUntil(() => !rotation.HasAnimatedProperties);

            try {
                window.Show();
                window.UpdateLayout();
                window.SetImage(TransitionBitmap());
                window.UpdateLayout();
                WaitUntil(() => TransitionField<bool>(window, "presentationSettled"));
                var canvas = FindVisual<Grid>(window, "ImageCanvas");
                var picture = FindVisual<Border>(window, "Picture");
                var localCenter = new Point(picture.ActualWidth / 2, picture.ActualHeight / 2);
                window.State.ActualSize();
                window.State.Pan(60, -40);
                ApplyViewerTransform(window);
                var pannedCenter = picture.TranslatePoint(localCenter, canvas);

                Click("Clockwise");
                Check(window.State.Rotation == 90 && rotation.Angle == 0 && rotation.HasAnimatedProperties &&
                    !scale.HasAnimatedProperties, "Clockwise rotation starts at the displayed angle and preserves fixed scale");
                WaitUntil(() => rotation.Angle > 0);
                double intermediate = rotation.Angle;
                var inside = picture.TranslatePoint(new Point(picture.ActualWidth - 1, 1), canvas);
                var outside = picture.TranslatePoint(new Point(picture.ActualWidth + 1, 1), canvas);
                Check(intermediate < 90 && scale.ScaleX == 1 &&
                    (picture.TranslatePoint(localCenter, canvas) - pannedCenter).Length < 1e-6 &&
                    (bool)hit.Invoke(window, new object[] { inside }) && !(bool)hit.Invoke(window, new object[] { outside }),
                    "The rotating frame keeps its panned center and supplies the hit bounds");

                PressRotationKey(ModifierKeys.None);
                PressRotationKey(ModifierKeys.None);
                PressRotationKey(ModifierKeys.None);
                Check(window.State.Rotation == 0 && rotation.Angle == intermediate, "Four quick quarter turns keep the current frame");
                WaitUntil(() => rotation.Angle > 270 || !rotation.HasAnimatedProperties);
                Check(rotation.Angle > 270, "Four turns animate through the final quadrant before normalizing");
                FinishRotation();
                Check(rotation.Angle == 0, "A full turn settles at zero degrees");

                PressRotationKey(ModifierKeys.Shift);
                WaitUntil(() => rotation.Angle < 0 || !rotation.HasAnimatedProperties);
                intermediate = rotation.Angle;
                Click("ZoomIn");
                Check(intermediate < 0 && intermediate > -90 && rotation.Angle == intermediate && window.State.Rotation == 270 &&
                    Math.Abs(window.State.Scale - 1.2) < 1e-6, "Zoom retargets from the visible counterclockwise frame");
                FinishRotation();
                Check(rotation.Angle == 270 && scale.ScaleX == window.State.Scale &&
                    (picture.TranslatePoint(localCenter, canvas) - pannedCenter).Length < 1e-6,
                    "Interleaved zoom and rotation settle at the same center");

                Click("Clockwise");
                WaitUntil(() => rotation.Angle > 270 && rotation.Angle < 360);
                intermediate = rotation.Angle;
                Click("Counterclockwise");
                Check(rotation.Angle == intermediate && window.State.Rotation == 270, "Opposite rotation retargets without jumping");
                FinishRotation();
                Check(rotation.Angle == 270, "Opposite inputs settle at the starting orientation");

                window.Width = 500;
                window.Height = 480;
                window.UpdateLayout();
                Click("Fit");
                FinishRotation();
                double fitScale = scale.ScaleX;
                Click("Clockwise");
                Check(window.State.Rotation == 0 && window.State.IsFit && window.State.Scale != fitScale &&
                    scale.ScaleX == fitScale && rotation.HasAnimatedProperties && scale.HasAnimatedProperties,
                    "Fit animates angle and the target fit ratio together");
                FinishRotation();
                Check(scale.ScaleX == window.State.Scale && offset.X == 0 && offset.Y == 0, "Rotated fit settles centered");

                Click("Clockwise");
                press.Invoke(window, new object[] { picture.TranslatePoint(localCenter, canvas) });
                Check(!window.IsClosing && !rotation.HasAnimatedProperties && rotation.Angle == 90, "Drag press settles the rotation");
                canvas.ReleaseMouseCapture();

                Click("Clockwise");
                window.Width = 480;
                window.UpdateLayout();
                Check(!rotation.HasAnimatedProperties && rotation.Angle == 180 && scale.ScaleX == window.State.Scale,
                    "A changed viewport applies the current rotation and fit ratio");
                Click("Clockwise");
                window.SetLoading();
                Check(!rotation.HasAnimatedProperties && !scale.HasAnimatedProperties, "Loading clears all view animation clocks");
                window.SetImage(TransitionBitmap());
                window.UpdateLayout();
                WaitUntil(() => TransitionField<bool>(window, "presentationSettled"));
                Check(window.State.Rotation == 0 && rotation.Angle == 0, "The next image starts upright");

                window.AnimationOverride = false;
                Click("Counterclockwise");
                Check(!rotation.HasAnimatedProperties && rotation.Angle == 270 && window.State.Rotation == 270,
                    "Disabled animation applies rotation immediately");
                window.AnimationOverride = true;
                Click("Clockwise");
                WaitUntil(() => rotation.Angle > 270 && rotation.Angle < 360);
                double closingAngle = rotation.Angle;
                var imageCenter = picture.TranslatePoint(localCenter, canvas);
                var imageCorner = picture.TranslatePoint(new Point(), canvas);
                window.CloseTargetRequested = () => TransitionSource();
                window.Close();
                var exitRotation = TransitionField<RotateTransform>(window, "transitionRotation");
                var ghost = FindVisual<Border>(window, "TransitionPicture");
                window.UpdateLayout();
                Check(!rotation.HasAnimatedProperties && exitRotation.HasAnimatedProperties &&
                    Math.Abs(exitRotation.Angle - (closingAngle - 360)) < 1e-6 &&
                    (ghost.TranslatePoint(localCenter, canvas) - imageCenter).Length < 1e-6 &&
                    (ghost.TranslatePoint(new Point(), canvas) - imageCorner).Length < 1e-6,
                    "Close keeps the displayed silhouette and takes the shorter route to upright");
                WaitUntil(() => !window.IsVisible);
            }
            finally { window.CloseImmediately(); }
        }
    }
}