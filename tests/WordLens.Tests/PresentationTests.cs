using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void PresentationTests() {
            var previous = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            try {
                foreach (string mode in new[] { "expand", "fade", "disabled", "input", "resize", "replace", "error", "close", "forced", "cancel" }) {
                    using (var cancellation = new CancellationTokenSource()) {
                        var viewer = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"),
                            mode == "expand" ? (Rect?)TransitionSource() : null) {
                            AnimationOverride = mode != "disabled"
                        };
                        try {
                            viewer.Show();
                            viewer.UpdateLayout();
                            viewer.SetLoading();
                            var wait = viewer.WaitForPresentationAsync(cancellation.Token);
                            Check(!wait.IsCompleted, "Presentation waits for loading: " + mode);
                            viewer.SetImage(TransitionBitmap());
                            Check(!wait.IsCompleted, "Presentation waits for image layout: " + mode);
                            viewer.UpdateLayout();
                            if (mode != "disabled") {
                                PumpViewer(70);
                                Check(!wait.IsCompleted, "Presentation waits through entrance: " + mode);
                            }
                            switch (mode) {
                                case "input":
                                    FindVisual<Button>(viewer, "ZoomInButton").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                                    break;
                                case "resize":
                                    viewer.Width -= 20;
                                    viewer.UpdateLayout();
                                    break;
                                case "replace":
                                    viewer.SetLoading();
                                    PumpViewer(60);
                                    Check(!wait.IsCompleted, "Replacing an entrance does not release deferred work");
                                    viewer.SetImage(TransitionBitmap());
                                    viewer.UpdateLayout();
                                    PumpViewer(70);
                                    Check(!wait.IsCompleted, "Wait follows replacement image entrance");
                                    break;
                                case "error":
                                    viewer.SetError("LoadFailed");
                                    break;
                                case "close":
                                    viewer.Close();
                                    break;
                                case "forced":
                                    viewer.CloseImmediately();
                                    break;
                                case "cancel":
                                    cancellation.Cancel();
                                    break;
                            }
                            WaitUntil(() => wait.IsCompleted);
                            bool canceled = mode == "close" || mode == "forced" || mode == "cancel";
                            Check(wait.IsCanceled == canceled && !wait.IsFaulted, "Presentation completion/cancellation: " + mode);
                            if (!canceled) {
                                Check(FindVisual<Border>(viewer, "TransitionPicture") == null &&
                                    (mode == "error" || FindVisual<Border>(viewer, "Picture").Visibility == Visibility.Visible),
                                    "Deferred work observes normal image/error layer: " + mode);
                                wait.GetAwaiter().GetResult();
                            }
                        }
                        finally { viewer.CloseImmediately(); }
                    }
                }
                // Reproduce a slow synchronous UI operation at the animation tail, then run
                // the same operation behind the production presentation barrier.
                foreach (bool gated in new[] { false, true }) {
                    var viewer = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"), TransitionSource()) { AnimationOverride = true };
                    var clock = Stopwatch.StartNew();
                    var frames = new List<double>();
                    EventHandler render = (s, e) => frames.Add(clock.Elapsed.TotalMilliseconds);
                    try {
                        viewer.Show();
                        viewer.UpdateLayout();
                        viewer.SetImage(TransitionBitmap());
                        viewer.UpdateLayout();
                        CompositionTarget.Rendering += render;
                        var task = BlockAfterEntrance(viewer, gated, () => {
                            bool settled = TransitionField<bool>(viewer, "presentationSettled");
                            Check(settled == gated, "200ms synchronous work starts on expected side of entrance: " + gated);
                            CompositionTarget.Rendering -= render;
                            // Keep measuring the legacy stall, but exclude work deliberately
                            // scheduled after the final image has already rendered.
                            if (!gated) {
                                CompositionTarget.Rendering += render;
                            }
                        });
                        WaitUntil(() => task.IsCompleted);
                        task.GetAwaiter().GetResult();
                        PumpViewer(100);
                        double maxGap = 0;
                        for (int i = 1; i < frames.Count; i++) {
                            maxGap = Math.Max(maxGap, frames[i] - frames[i - 1]);
                        }
                        Console.WriteLine("EntranceBlockingProbe Gated=" + gated + " Frames=" + frames.Count + " MaxGapMs=" + maxGap.ToString("F1"));
                        Check(frames.Count >= 2, "Entrance frame probe captured frames: " + gated);
                    }
                    finally { CompositionTarget.Rendering -= render; viewer.CloseImmediately(); }
                }
            }
            finally { SynchronizationContext.SetSynchronizationContext(previous); }
        }

        private static async Task BlockAfterEntrance(ViewerWindow viewer, bool gated, Action beforeBlock) {
            if (gated) {
                await viewer.WaitForPresentationAsync(CancellationToken.None);
            }
            else {
                await Task.Delay(280);
            }
            beforeBlock();
            Thread.Sleep(200); // Deliberate test-only stand-in for an uninterruptible Word COM call.
        }
    }
}