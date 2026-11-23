using System;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void ViewerDpiTests() {
            ColdSetProcessDpiAware();
            var originalContext = SynchronizationContext.Current;
            var host = Dispatcher.CurrentDispatcher;
            IntPtr source = IntPtr.Zero;
            ViewerSession viewer = null;
            using (var runtime = new ViewerRuntime()) {
                try {
                    SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
                    System.Windows.Forms.Screen[] screens;
                    using (var dpi = new ViewerDpi()) {
                        screens = System.Windows.Forms.Screen.AllScreens.OrderByDescending(screen => screen.Primary).ToArray();
                        var area = screens[0].WorkingArea;
                        source = DpiCreateWindow(0, "STATIC", "WordLens live DPI source", unchecked((int)0x90000000),
                            area.Left + 10, area.Top + 10, 200, 100, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero, IntPtr.Zero);
                    }
                    Check(source != IntPtr.Zero, "Create private PMv2 owner for live DPI tests");
                    WaitUntil(() => runtime.Warmup.IsCompleted);
                    Check(runtime.Warmup.Result.Status == ViewerWarmupStatus.Completed, "Live DPI test starts after offscreen warmup");
                    viewer = new ViewerSession(runtime, source, CultureInfo.GetCultureInfo("en"), null,
                        (action, version) => host.InvokeAsync(action).Task,
                        direction => { }, () => { }, () => { }, () => { }, token => null,
                        () => { }, () => { }, () => { }, message => Console.WriteLine(message));
                    WaitUntil(() => viewer.Ready.IsCompleted);
                    viewer.Ready.GetAwaiter().GetResult();
                    var pixels = new byte[200 * 120 * 4];
                    for (int i = 0; i < pixels.Length; i += 4) {
                        pixels[i + 1] = 180;
                        pixels[i + 3] = 255;
                    }
                    var bitmap = BitmapSource.Create(200, 120, 96, 96, PixelFormats.Bgra32, null, pixels, 800);
                    bitmap.Freeze();
                    viewer.SetLoading(1);
                    var image = viewer.SetImageAsync(bitmap, 1);
                    WaitUntil(() => image.IsCompleted);
                    Check(image.GetAwaiter().GetResult(), "Live DPI fixture publishes current image version");
                    SessionDo(viewer, window => { window.AnimationOverride = false; window.UpdateLayout(); });
                    CheckViewerMonitorScale(viewer, screens[0].Bounds, DpiGetWindowDpi(source));
                    foreach (bool fit in new[] { false, true }) {
                        SessionDo(viewer, window => {
                            window.AnimationOverride = false;
                            window.State.ActualSize();
                            if (fit) {
                                window.State.Fit();
                            }
                            else {
                                window.State.Zoom(1);
                            }
                            ApplyViewerTransform(window);
                        });
                        foreach (var screen in screens.Skip(1).Concat(new[] { screens[0] })) {
                            using (var dpi = new ViewerDpi()) {
                                Check(DpiMoveWindow(source, IntPtr.Zero, screen.Bounds.Left + 10, screen.Bounds.Top + 10,
                                    200, 100, 0x0014), "Move live preview owner to " + screen.DeviceName);
                            }
                            SessionDo(viewer, window => {
                                var handle = new WindowInteropHelper(window).Handle;
                                window.State.Rotate(-1);
                                ApplyViewerTransform(window);
                                window.AnimationOverride = true;
                                FindVisual<Button>(window, "ClockwiseButton").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                                Check(TransitionField<RotateTransform>(window, "pictureRotation").HasAnimatedProperties,
                                    "Rotation is active before moving the preview");
                                Check(DpiMoveWindow(handle, IntPtr.Zero, screen.Bounds.Left, screen.Bounds.Top,
                                    screen.Bounds.Width, screen.Bounds.Height, 0x0014), "Trigger real preview DPI change");
                            });
                            uint expectedDpi = DpiGetWindowDpi(source);
                            WaitUntil(() => SessionRead(viewer, window =>
                                Math.Abs(PresentationSource.FromVisual(window).CompositionTarget.TransformToDevice.M11 - expectedDpi / 96.0) < .001 &&
                                Math.Abs(window.State.ViewWidth - screen.Bounds.Width) < 1 &&
                                Math.Abs(window.State.ViewHeight - screen.Bounds.Height) < 1 &&
                                !TransitionField<RotateTransform>(window, "pictureRotation").HasAnimatedProperties));
                            SessionDo(viewer, window => {
                                window.UpdateLayout();
                                Check(window.State.Rotation == 90, "Monitor move preserves the requested rotation");
                                Check(window.State.IsFit == fit && (fit || Math.Abs(window.State.Scale - 1.2) < .0001),
                                    "Live DPI change preserves fixed/fit mode: fit=" + fit);
                                if (fit) {
                                    Check(Math.Abs(window.State.Scale - Math.Min(.9 * screen.Bounds.Width / 120, .9 * screen.Bounds.Height / 200)) < .001,
                                        "Live DPI change recomputes fit at current monitor");
                                }
                                CheckViewerPhysicalImage(window, "live DPI change fit=" + fit + " DPI=" + expectedDpi);
                            });
                        }
                    }
                }
                finally {
                    SessionClose(viewer);
                    if (source != IntPtr.Zero) {
                        DpiDestroyWindow(source);
                    }
                    runtime.Dispose();
                    WaitUntil(() => runtime.Stopped.IsCompleted);
                    SynchronizationContext.SetSynchronizationContext(originalContext);
                }
            }
        }
    }
}