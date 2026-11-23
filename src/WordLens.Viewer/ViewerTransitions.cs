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
        private const double ViewDurationMilliseconds = 200;
        private DoubleAnimationUsingKeyFrames viewAnimation;
        private double targetPictureAngle;
        private readonly Canvas transitionCanvas = new Canvas { Name = "TransitionCanvas", IsHitTestVisible = false, ClipToBounds = true };
        private readonly List<UIElement> controlLayers = new List<UIElement>();
        private Rect? initialBounds;
        private bool firstImageShown, loadingStarted, closing, finalClose;
        private bool finalCloseNotified;
        private bool finalHandoffPending, finalHandoffComplete;
        private CancellationTokenSource closeTargetLookup;
        private readonly System.Diagnostics.Stopwatch exitClock = new System.Diagnostics.Stopwatch();
        internal Func<CancellationToken, Task<Rect?>> CloseTargetRequestedAsync {
            get; set;
        }
        internal Func<Task> BeforeFinalCloseAsync {
            get; set;
        }
        internal event Action<string> TransitionMeasured;
        internal event Action FirstImageRendered;
        private bool startupImageMeasured;
        private void MeasureFirstImage(object sender, EventArgs e) {
            CompositionTarget.Rendering -= MeasureFirstImage;
            if (!IsClosing && bitmap != null && !imageLoading) {
                FirstImageRendered?.Invoke();
            }
            else {
                startupImageMeasured = false;
            }
        }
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

        private static DoubleAnimationUsingKeyFrames EntranceAnimation(double from, double to, double milliseconds = 400) {
            var animation = new DoubleAnimationUsingKeyFrames { Duration = TimeSpan.FromMilliseconds(milliseconds), FillBehavior = FillBehavior.Stop };
            animation.KeyFrames.Add(new LinearDoubleKeyFrame(from, KeyTime.FromTimeSpan(TimeSpan.Zero)));
            animation.KeyFrames.Add(new SplineDoubleKeyFrame(to, KeyTime.FromTimeSpan(TimeSpan.FromMilliseconds(milliseconds)),
                new KeySpline(.25, .8, .25, 1)));
            return animation;
        }
        private Point TargetPictureOffset => new Point(state.X / dpiX, state.Y / dpiY);
        private Point DisplayedPictureOffset => new Point(pictureOffset.X, pictureOffset.Y);
        private void CancelViewAnimation() {
            if (viewAnimation == null) {
                return;
            }

            viewAnimation = null;
            pictureScale.BeginAnimation(ScaleTransform.ScaleXProperty, null);
            pictureScale.BeginAnimation(ScaleTransform.ScaleYProperty, null);
            pictureRotation.BeginAnimation(RotateTransform.AngleProperty, null);
            pictureOffset.BeginAnimation(TranslateTransform.XProperty, null);
            pictureOffset.BeginAnimation(TranslateTransform.YProperty, null);
        }
        private void SetDisplayedView(double scale, double angle, Point offset) {
            CancelViewAnimation();
            pictureScale.ScaleX = pictureScale.ScaleY = scale;
            pictureRotation.Angle = angle;
            pictureOffset.X = offset.X;
            pictureOffset.Y = offset.Y;
        }
        private void FreezeDisplayedView() {
            if (viewAnimation != null) {
                SetDisplayedView(pictureScale.ScaleX, pictureRotation.Angle, DisplayedPictureOffset);
            }
        }
        private static DoubleAnimationUsingKeyFrames CreateViewAnimation(double from, double to) {
            var animation = EntranceAnimation(from, to, ViewDurationMilliseconds);
            animation.FillBehavior = FillBehavior.HoldEnd;
            return animation;
        }
        private void AnimateView(double toAngle) {
            double fromScale = pictureScale.ScaleX, toScale = state.Scale;
            double fromAngle = pictureRotation.Angle;
            int settledAngle = state.Rotation;
            Point fromOffset = DisplayedPictureOffset, toOffset = TargetPictureOffset;
            if (fromScale == toScale && fromAngle == toAngle && fromOffset == toOffset) {
                SetDisplayedView(toScale, settledAngle, toOffset);
                RefreshPointer();
                return;
            }

            // Retarget from the visible frame. PreviewState already contains the new destination.
            SetDisplayedView(fromScale, fromAngle, fromOffset);
            targetPictureAngle = toAngle;
            var angleAnimation = CreateViewAnimation(fromAngle, toAngle);
            viewAnimation = angleAnimation;
            angleAnimation.Completed += (s, e) => {
                if (viewAnimation == angleAnimation) {
                    SetDisplayedView(toScale, settledAngle, toOffset);
                    RefreshPointer();
                }
            };
            if (fromScale != toScale) {
                pictureScale.BeginAnimation(ScaleTransform.ScaleXProperty, CreateViewAnimation(fromScale, toScale));
                pictureScale.BeginAnimation(ScaleTransform.ScaleYProperty, CreateViewAnimation(fromScale, toScale));
            }
            if (fromOffset.X != toOffset.X) {
                pictureOffset.BeginAnimation(TranslateTransform.XProperty, CreateViewAnimation(fromOffset.X, toOffset.X));
            }
            if (fromOffset.Y != toOffset.Y) {
                pictureOffset.BeginAnimation(TranslateTransform.YProperty, CreateViewAnimation(fromOffset.Y, toOffset.Y));
            }
            pictureRotation.BeginAnimation(RotateTransform.AngleProperty, angleAnimation);
        }
        private void Animate(Animatable target, DependencyProperty property, double from, double to, Action done = null, double milliseconds = 400) {
            int version = transitionVersion;
            var animation = EntranceAnimation(from, to, milliseconds);
            animation.FillBehavior = FillBehavior.HoldEnd;
            animation.Completed += (s, e) => {
                // Detached clocks can still complete. Never let one overwrite a newer
                // transition or remove the animation currently attached to this property.
                if (version != transitionVersion || finalClose || closed) {
                    return;
                }
                target.SetValue(property, to);
                target.BeginAnimation(property, null);
                done?.Invoke();
            };
            target.SetValue(property, from);
            target.BeginAnimation(property, animation);
        }
        private void Fade(UIElement target, double to, Action done = null, double milliseconds = 400, Func<bool> isCurrent = null) {
            int version = transitionVersion;
            double from = target.Opacity;
            var animation = EntranceAnimation(from, to, milliseconds);
            animation.FillBehavior = FillBehavior.HoldEnd;
            animation.Completed += (s, e) => {
                if (version != transitionVersion || finalClose || closed || (isCurrent != null && !isCurrent())) {
                    return;
                }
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
            double width = bitmap.PixelWidth, height = bitmap.PixelHeight;
            transitionScale = new ScaleTransform(scale, scale);
            transitionRotation = new RotateTransform(Math.IEEERemainder(rotation, 360));
            transitionCenter = new TranslateTransform(center.X, center.Y);
            var transform = new TransformGroup();
            transform.Children.Add(transitionScale);
            transform.Children.Add(transitionRotation);
            transform.Children.Add(new ScaleTransform(1 / dpiX, 1 / dpiY));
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
        private void MoveTransition(Point center, double scale, double angle, Action done, double milliseconds = 400) {
            Animate(transitionScale, ScaleTransform.ScaleXProperty, transitionScale.ScaleX, scale, milliseconds: milliseconds);
            Animate(transitionScale, ScaleTransform.ScaleYProperty, transitionScale.ScaleY, scale, milliseconds: milliseconds);
            Animate(transitionRotation, RotateTransform.AngleProperty, transitionRotation.Angle, angle, milliseconds: milliseconds);
            Animate(transitionCenter, TranslateTransform.XProperty, transitionCenter.X, center.X, milliseconds: milliseconds);
            Animate(transitionCenter, TranslateTransform.YProperty, transitionCenter.Y, center.Y, done, milliseconds);
        }
        private void StartPictureEntrance() {
            if (!startupImageMeasured) {
                startupImageMeasured = true;
                CompositionTarget.Rendering += MeasureFirstImage;
            }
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
            // Keep the frame the user saw while the close target is being queried.
            FreezeDisplayedView();
            buttons["Locate"].IsEnabled = false;
            SetIndexLoading(false);
            ChangePresentation(false);
            EndDrag();
            picture.LayoutUpdated -= PictureLayoutReady;
            ++transitionVersion; // Invalidates entrance completion without jumping to its final frame.
            if (transitionPicture != null) {
                // Stop the entrance before target lookup can yield or pump messages.
                // Invalidating its completion alone leaves the animation clocks running.
                FreezeTransition();
                double opacity = transitionPicture.Opacity;
                transitionPicture.BeginAnimation(OpacityProperty, null);
                transitionPicture.Opacity = opacity;
            }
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
            Task<Rect?> pendingTarget = null;
            CancellationToken lookupToken = default(CancellationToken);
            var lookupClock = System.Diagnostics.Stopwatch.StartNew();
            if (bitmap != null && AnimationsEnabled && !locateClose) {
                try {
                    if (CloseTargetRequestedAsync != null) {
                        closeTargetLookup = new CancellationTokenSource();
                        lookupToken = closeTargetLookup.Token;
                        var request = CloseTargetRequestedAsync(lookupToken);
                        if (await Task.WhenAny(request, Task.Delay(80)) == request) {
                            target = await request;
                        }
                        else {
                            pendingTarget = request;
                        }
                    }
                    else {
                        target = CloseTargetRequested?.Invoke();
                    }
                }
                catch (Exception) { target = null; } // Position lookup must never prevent closing.
            }
            if (closed || finalClose || lookupVersion != transitionVersion) {
                CancelCloseTargetLookup();
                if (pendingTarget != null) {
                    ObserveAbandonedTarget(pendingTarget);
                }
                return;
            }
            StartMeasurement("Exit");
            exitClock.Restart();
            if (bitmap != null && transitionPicture == null) {
                var center = new Point(canvas.ActualWidth / 2 + pictureOffset.X, canvas.ActualHeight / 2 + pictureOffset.Y);
                CreateTransition(center, pictureScale.ScaleX, pictureRotation.Angle, picture.Opacity);
            }
            foreach (var control in controlLayers) {
                Fade(control, 0);
            }
            Fade(messages, 0);
            Fade(mask, 0);
            int version = transitionVersion;
            Action complete = () => {
                if (version == transitionVersion && closing && !closed) {
                    if (closeTargetLookup != null) {
                        TransitionMeasured?.Invoke("CloseTarget=FadeDeadline");
                    }
                    CloseImmediately();
                }
            };
            if (transitionPicture != null) {
                if (TryTarget(target, out Point center, out double scale)) {
                    MoveTransition(center, scale, 0, complete);
                    Fade(transitionPicture, 1);
                }
                else {
                    FreezeTransition();
                    Fade(transitionPicture, 0, complete, isCurrent: () => version == transitionVersion && !finalClose && !closed);
                }
            }
            else {
                Fade(transitionCanvas, 0, complete);
            }
            if (pendingTarget != null) {
                TransitionMeasured?.Invoke("CloseTarget=PendingAfter80Ms");
                ObserveLateTarget(pendingTarget, version, lookupClock, lookupToken);
            }
            else {
                CancelCloseTargetLookup();
                TransitionMeasured?.Invoke("CloseTarget=" + (TryTarget(target, out _, out _) ? "Return" : "FadeUnavailable") +
                    " LookupMs=" + lookupClock.ElapsedMilliseconds);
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
        private void CancelCloseTargetLookup() {
            var lookup = closeTargetLookup;
            closeTargetLookup = null;
            if (lookup != null) {
                lookup.Cancel();
                lookup.Dispose();
            }
        }
        private static async void ObserveAbandonedTarget(Task<Rect?> request) {
            try {
                await request.ConfigureAwait(false);
            }
            catch (Exception) { }
        }
        private async void ObserveLateTarget(Task<Rect?> request, int version, System.Diagnostics.Stopwatch lookupClock, CancellationToken token) {
            try {
                // A provider may ignore cancellation. Stop retaining the window at the exit
                // deadline while still observing any eventual failure from that provider.
                var canceled = NewPresentationSignal();
                using (token.Register(() => canceled.TrySetResult(true))) {
                    if (await Task.WhenAny(request, canceled.Task) != request || token.IsCancellationRequested) {
                        ObserveAbandonedTarget(request);
                        return;
                    }
                }
                var target = await request;
                double remaining = 400 - exitClock.Elapsed.TotalMilliseconds;
                if (closed || finalClose || version != transitionVersion || transitionPicture == null || remaining <= 0) {
                    return;
                }
                if (!TryTarget(target, out Point center, out double scale)) {
                    TransitionMeasured?.Invoke("CloseTarget=FadeUnavailable LookupMs=" + lookupClock.ElapsedMilliseconds);
                    return;
                }
                // Replace the fade from its current frame, preserving the original exit deadline.
                int returnVersion = ++transitionVersion;
                FreezeTransition();
                double opacity = transitionPicture.Opacity;
                transitionPicture.BeginAnimation(OpacityProperty, null);
                transitionPicture.Opacity = opacity;
                Fade(transitionPicture, 0, milliseconds: remaining,
                    isCurrent: () => returnVersion == transitionVersion && !finalClose && !closed);
                MoveTransition(center, scale, 0, () => {
                    if (returnVersion == transitionVersion && !finalClose && !closed) {
                        CloseImmediately();
                    }
                }, remaining);
                TransitionMeasured?.Invoke("CloseTarget=LateReturn LookupMs=" + lookupClock.ElapsedMilliseconds);
            }
            catch (Exception) {
                if (!closed && !finalClose && version == transitionVersion) {
                    TransitionMeasured?.Invoke("CloseTarget=FadeLookupFailed LookupMs=" + lookupClock.ElapsedMilliseconds);
                }
            }
            finally { CancelCloseTargetLookup(); }
        }
        private async void CompleteHandoffAsync() {
            finalHandoffPending = true;
            var handoff = BeforeFinalCloseAsync;
            // Even an already-completed acknowledgement must not reenter Window.Close
            // while its original OnClosing call is still on the stack.
            await System.Windows.Threading.Dispatcher.Yield();
            if (closed) {
                return;
            }
            // Leave the HWND alive until its owner is enabled; never block this dispatcher.
            try {
                await handoff();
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
            CancelCloseTargetLookup();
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
            CancelCloseTargetLookup();
            if (!closing) {
                closing = true;
                FreezeDisplayedView();
                buttons["Locate"].IsEnabled = false;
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