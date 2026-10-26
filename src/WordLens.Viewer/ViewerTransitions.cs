using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Animation;

namespace WordLens.Viewer {
    public sealed partial class ViewerWindow {
        private readonly Canvas transitionCanvas = new Canvas { Name = "TransitionCanvas", IsHitTestVisible = false, ClipToBounds = true };
        private readonly List<UIElement> controlLayers = new List<UIElement>();
        private Rect? initialBounds;
        private bool firstImageShown, loadingStarted, closing, finalClose;
        private bool finalCloseNotified;
        private bool finalHandoffPending, finalHandoffComplete;
        internal Func<CancellationToken, Task<Rect?>> CloseTargetRequestedAsync {
            get; set;
        }
        internal Func<Task> BeforeFinalCloseAsync {
            get; set;
        }
        internal event Action<string> TransitionMeasured;
        private readonly System.Diagnostics.Stopwatch frameClock = new System.Diagnostics.Stopwatch();
        private readonly List<double> frameIntervals = new List<double>();
        private double lastFrame;
        private string measuredTransition;
        [System.Diagnostics.Conditional("DEBUG")]
        private void StartMeasurement(string name) {
            EndMeasurement();
            measuredTransition = name;
            frameIntervals.Clear();
            lastFrame = 0;
            frameClock.Restart();
            CompositionTarget.Rendering += MeasureFrame;
        }
        private void MeasureFrame(object sender, EventArgs e) {
            double now = frameClock.Elapsed.TotalMilliseconds;
            frameIntervals.Add(now - lastFrame);
            lastFrame = now;
        }
        private void EndMeasurement() {
            if (!frameClock.IsRunning) {
                return;
            }
            CompositionTarget.Rendering -= MeasureFrame;
            frameClock.Stop();
            frameIntervals.Sort();
            int count = frameIntervals.Count;
            TransitionMeasured?.Invoke(string.Format(System.Globalization.CultureInfo.InvariantCulture,
                "Transition={0} RenderCallbacks={1} P95Ms={2:F1} MaxGapMs={3:F1} ElapsedMs={4}",
                measuredTransition, count, count == 0 ? 0 : frameIntervals[(int)Math.Ceiling(count * .95) - 1],
                count == 0 ? 0 : frameIntervals[count - 1], frameClock.ElapsedMilliseconds));
        }
        private int transitionVersion;
        private Border transitionPicture;
        private ScaleTransform transitionScale;
        private RotateTransform transitionRotation;
        private TranslateTransform transitionCenter;
        private bool presentationSettled;
        private TaskCompletionSource<bool> presentationChanged = NewPresentationSignal();
        private static TaskCompletionSource<bool> NewPresentationSignal() =>
            new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);

        private void ChangePresentation(bool settled) {
            presentationSettled = settled;
            var previous = presentationChanged;
            presentationChanged = NewPresentationSignal();
            previous.TrySetResult(true);
        }

        // Follow replacements rather than letting an old image release deferred Word work.
        // ContextIdle runs below layout/render; it is not a substitute for animation completion.
        internal async Task WaitForPresentationAsync(CancellationToken token) {
            Dispatcher.VerifyAccess();
            var canceled = NewPresentationSignal();
            using (token.Register(() => canceled.TrySetCanceled())) {
                while (true) {
                    token.ThrowIfCancellationRequested();
                    if (IsClosing) {
                        throw new OperationCanceledException();
                    }
                    var generation = presentationChanged;
                    if (!presentationSettled) {
                        await Task.WhenAny(generation.Task, canceled.Task);
                        continue;
                    }
                    await Dispatcher.InvokeAsync(() => { }, System.Windows.Threading.DispatcherPriority.ContextIdle, token);
                    token.ThrowIfCancellationRequested();
                    if (IsClosing) {
                        throw new OperationCanceledException();
                    }
                    if (presentationSettled && generation == presentationChanged) {
                        return;
                    }
                }
            }
        }
        internal bool? AnimationOverride {
            get; set;
        }
        private bool AnimationsEnabled => AnimationOverride ?? SystemParameters.ClientAreaAnimation;

        private static DoubleAnimationUsingKeyFrames EntranceAnimation(double from, double to) {
            var animation = new DoubleAnimationUsingKeyFrames { Duration = TimeSpan.FromMilliseconds(400), FillBehavior = FillBehavior.Stop };
            animation.KeyFrames.Add(new LinearDoubleKeyFrame(from, KeyTime.FromTimeSpan(TimeSpan.Zero)));
            animation.KeyFrames.Add(new SplineDoubleKeyFrame(to, KeyTime.FromTimeSpan(TimeSpan.FromMilliseconds(400)),
                new KeySpline(.25, .8, .25, 1)));
            return animation;
        }
        private static void Animate(Animatable target, DependencyProperty property, double from, double to, Action done = null) {
            var animation = EntranceAnimation(from, to);
            animation.FillBehavior = FillBehavior.HoldEnd;
            animation.Completed += (s, e) => {
                target.SetValue(property, to);
                target.BeginAnimation(property, null);
                done?.Invoke();
            };
            target.SetValue(property, from);
            target.BeginAnimation(property, animation);
        }
        private static void Fade(UIElement target, double to, Action done = null) {
            double from = target.Opacity;
            var animation = EntranceAnimation(from, to);
            animation.FillBehavior = FillBehavior.HoldEnd;
            animation.Completed += (s, e) => {
                target.Opacity = to;
                target.BeginAnimation(OpacityProperty, null);
                done?.Invoke();
            };
            target.Opacity = from;
            target.BeginAnimation(OpacityProperty, animation);
        }
        private bool TryTarget(Rect? bounds, out Point center, out double scale) {
            center = default(Point);
            scale = 1;
            if (!bounds.HasValue || bitmap == null || !IsLoaded) {
                return false;
            }
            var origin = canvas.PointToScreen(new Point());
            return TransitionGeometry.TryMap(bounds.Value, new Rect(origin.X, origin.Y,
                canvas.ActualWidth * dpiX, canvas.ActualHeight * dpiY), bitmap.PixelWidth, bitmap.PixelHeight,
                dpiX, dpiY, out center, out scale);
        }
        private Point NormalCenter => new Point(canvas.ActualWidth / 2 + state.X / dpiX, canvas.ActualHeight / 2 + state.Y / dpiY);
        private void CreateTransition(Point center, double scale, double rotation, double opacity) {
            double width = bitmap.PixelWidth / dpiX, height = bitmap.PixelHeight / dpiY;
            transitionScale = new ScaleTransform(scale, scale);
            transitionRotation = new RotateTransform(rotation > 180 ? rotation - 360 : rotation);
            transitionCenter = new TranslateTransform(center.X, center.Y);
            var transform = new TransformGroup();
            transform.Children.Add(transitionScale);
            transform.Children.Add(transitionRotation);
            transform.Children.Add(transitionCenter);
            var transitionImage = new Image { Source = bitmap, Stretch = Stretch.Fill };
            RenderOptions.SetBitmapScalingMode(transitionImage, BitmapScalingMode.Fant);
            transitionPicture = new Border {
                Name = "TransitionPicture",
                Width = width,
                Height = height,
                Background = picture.Background,
                Opacity = opacity,
                RenderTransformOrigin = new Point(.5, .5),
                RenderTransform = transform,
                Child = transitionImage
            };
            Canvas.SetLeft(transitionPicture, -width / 2);
            Canvas.SetTop(transitionPicture, -height / 2);
            transitionCanvas.Children.Add(transitionPicture);
            picture.Visibility = Visibility.Hidden;
        }
        private void MoveTransition(Point center, double scale, double angle, Action done) {
            Animate(transitionScale, ScaleTransform.ScaleXProperty, transitionScale.ScaleX, scale);
            Animate(transitionScale, ScaleTransform.ScaleYProperty, transitionScale.ScaleY, scale);
            Animate(transitionRotation, RotateTransform.AngleProperty, transitionRotation.Angle, angle);
            Animate(transitionCenter, TranslateTransform.XProperty, transitionCenter.X, center.X);
            Animate(transitionCenter, TranslateTransform.YProperty, transitionCenter.Y, center.Y, done);
        }
        private void StartPictureEntrance() {
            bool first = !firstImageShown;
            firstImageShown = true;
            if (!AnimationsEnabled) {
                ChangePresentation(true);
                return;
            }
            int version = ++transitionVersion;
            StartMeasurement("Entrance");
            if (first && TryTarget(initialBounds, out Point center, out double scale)) {
                CreateTransition(center, scale, 0, 1);
                MoveTransition(NormalCenter, state.Scale, state.Rotation, () => {
                    if (version == transitionVersion && !IsClosing) {
                        ResetPictureEntrance();
                        RefreshPointer();
                    }
                });
            }
            else {
                CreateTransition(NormalCenter, state.Scale, state.Rotation, 0);
                Fade(transitionPicture, 1, () => {
                    if (version == transitionVersion && !IsClosing) {
                        ResetPictureEntrance();
                        RefreshPointer();
                    }
                });
            }
        }
        private void ResetPictureEntrance() {
            ClearPictureEntrance();
            if (bitmap != null && !IsClosing) {
                ChangePresentation(true);
            }
        }
        private void ClearPictureEntrance() {
            EndMeasurement();
            picture.LayoutUpdated -= PictureLayoutReady;
            ++transitionVersion;
            if (transitionPicture != null) {
                FreezeTransition();
                transitionPicture.BeginAnimation(OpacityProperty, null);
                ((Image)transitionPicture.Child).Source = null;
            }
            transitionCanvas.Children.Clear();
            transitionPicture = null;
            transitionScale = null;
            transitionRotation = null;
            transitionCenter = null;
            picture.BeginAnimation(OpacityProperty, null);
            picture.Opacity = 1;
            if (bitmap != null && !IsClosing) {
                picture.Visibility = Visibility.Visible;
            }
        }
        private async void AnimateClosing(object sender, CancelEventArgs e) {
            if (finalClose || closed) {
                return;
            }
            e.Cancel = true;
            if (closing) {
                return;
            }
            closing = true;
            SetIndexLoading(false);
            ChangePresentation(false);
            EndDrag();
            picture.LayoutUpdated -= PictureLayoutReady;
            ++transitionVersion; // Invalidates entrance completion without jumping to its final frame.
            EndMeasurement();
            int lookupVersion = transitionVersion;
            ClosingStarted?.Invoke();
            exportCancellation.Cancel();
            IsHitTestVisible = false;
            if (!AnimationsEnabled || !IsLoaded) {
                finalClose = true;
                e.Cancel = false;
                return;
            }
            Rect? target = null;
            if (bitmap != null && AnimationsEnabled) {
                try {
                    if (CloseTargetRequestedAsync != null) {
                        using (var lookup = new CancellationTokenSource()) {
                            var request = CloseTargetRequestedAsync(lookup.Token);
                            if (await Task.WhenAny(request, Task.Delay(80)) == request) {
                                target = await request;
                            }
                            else {
                                ObserveLateTarget(request);
                            }
                            lookup.Cancel();
                        }
                    }
                    else {
                        target = CloseTargetRequested?.Invoke();
                    }
                }
                catch (Exception) { target = null; } // Position lookup must never prevent closing.
            }
            if (closed || finalClose || lookupVersion != transitionVersion) {
                return;
            }
            StartMeasurement("Exit");
            if (bitmap != null && transitionPicture == null) {
                CreateTransition(NormalCenter, state.Scale, state.Rotation, picture.Opacity);
            }
            foreach (var control in controlLayers) {
                Fade(control, 0);
            }
            Fade(messages, 0);
            Fade(mask, 0);
            int version = transitionVersion;
            Action complete = () => { if (version == transitionVersion && closing && !closed) { CloseImmediately(); } };
            if (transitionPicture != null) {
                if (TryTarget(target, out Point center, out double scale)) {
                    MoveTransition(center, scale, 0, complete);
                    Fade(transitionPicture, 1);
                }
                else {
                    FreezeTransition();
                    Fade(transitionPicture, 0, complete);
                }
            }
            else {
                Fade(transitionCanvas, 0, complete);
            }
        }
        protected override void OnClosing(CancelEventArgs e) {
            base.OnClosing(e);
            if (!e.Cancel && !closed && BeforeFinalCloseAsync != null && !finalHandoffComplete) {
                e.Cancel = true;
                if (!finalHandoffPending) {
                    CompleteHandoffAsync();
                }
                return;
            }
            // Run after Closing handlers have decided whether destruction is allowed.
            // A disabled owner must be enabled while this HWND still exists, so Windows
            // can activate it directly instead of briefly activating another window.
            if (!e.Cancel && !closed && !finalCloseNotified) {
                finalCloseNotified = true;
                BeforeFinalClose?.Invoke();
                // A cross-thread owner is not always Windows' next activation choice:
                // another window in this process can briefly win when this HWND dies.
                // Transfer only at the final boundary, after the owner acknowledged
                // enabling, and only while this preview still owns the foreground.
                if (finalHandoffComplete && sourceHandle != IntPtr.Zero && IsWindow(sourceHandle) &&
                    IsWindowEnabled(sourceHandle) && GetForegroundWindow() == new System.Windows.Interop.WindowInteropHelper(this).Handle) {
                    SetForegroundWindow(sourceHandle);
                }
            }
        }
        private static async void ObserveLateTarget(Task<Rect?> request) {
            try {
                await request;
            }
            catch (Exception) { }
        }
        private async void CompleteHandoffAsync() {
            finalHandoffPending = true;
            // Even an already-completed acknowledgement must not reenter Window.Close
            // while its original OnClosing call is still on the stack.
            await System.Windows.Threading.Dispatcher.Yield();
            // Leave the HWND alive until its owner is enabled; never block this dispatcher.
            try {
                await BeforeFinalCloseAsync();
            }
            catch (OperationCanceledException) { }
            finally {
                finalHandoffComplete = true;
                finalClose = true;
                if (!closed) {
                    Close();
                }
            }
        }
        private static void Freeze(Animatable target, DependencyProperty property) {
            double current = (double)target.GetValue(property);
            target.BeginAnimation(property, null);
            target.SetValue(property, current);
        }
        private void FreezeTransition() {
            Freeze(transitionScale, ScaleTransform.ScaleXProperty);
            Freeze(transitionScale, ScaleTransform.ScaleYProperty);
            Freeze(transitionRotation, RotateTransform.AngleProperty);
            Freeze(transitionCenter, TranslateTransform.XProperty);
            Freeze(transitionCenter, TranslateTransform.YProperty);
        }
        private void ViewportChanging() {
            if (closed) {
                return;
            }
            if (!closing) {
                ResetPictureEntrance();
                return;
            }
            if (transitionPicture == null) {
                return;
            }
            FreezeTransition();
            int version = ++transitionVersion;
            Fade(transitionPicture, 0, () => { if (version == transitionVersion && !closed) { CloseImmediately(); } });
        }
        public void CloseImmediately() {
            if (closed) {
                return;
            }
            if (!closing) {
                closing = true;
                SetIndexLoading(false);
                ChangePresentation(false);
                ClosingStarted?.Invoke();
                exportCancellation.Cancel();
            }
            finalClose = true;
            EndMeasurement();
            Close();
        }
    }
}