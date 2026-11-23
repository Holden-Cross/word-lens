using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using System.Windows.Threading;
using WordLens.Viewer;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void WordMonitorTests(bool waitForWarmup = false) {
            // As in the cold-start probes, keep WPF initialization from changing
            // this standalone process's interpretation of synthetic mouse input.
            ColdSetProcessDpiAware();
            string directory = Path.Combine(Path.GetTempPath(), "WordLensMonitors-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            var previousSynchronization = SynchronizationContext.Current;
            var originalDpi = DpiGetThreadContext();
            WordInterop.Application app = null;
            WordInterop.Document doc = null;
            try {
                SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
                DpiSetThreadContext(new IntPtr(-4));
                var screens = Screen.AllScreens.OrderByDescending(screen => screen.Primary).ToArray();
                DpiSetThreadContext(originalDpi);
                Console.WriteLine("Monitor coverage: " + string.Join("; ", screens.Select(screen => screen.DeviceName + " " + screen.Bounds)));
                if (screens.Length < 2) {
                    Console.WriteLine("SKIP physical cross-monitor coverage: only one monitor is available. Exercising DPI callback mismatch on that monitor.");
                }
                string path = Path.Combine(directory, "image.png");
                using (var image = new System.Drawing.Bitmap(200, 120)) {
                    image.Save(path, System.Drawing.Imaging.ImageFormat.Png);
                }
                app = new WordInterop.Application { Visible = true };
                doc = app.Documents.Add();
                doc.Content.Text = "WordLens text double-click\r\r";
                var picture = doc.InlineShapes.AddPicture(path, false, true, doc.Range(doc.Content.End - 1, doc.Content.End - 1));
                picture.Width = 120;
                picture.Height = 72;
                var floating = doc.Shapes.AddPicture(path, false, true, Left: 300, Top: 100, Anchor: doc.Range(0, 0));
                floating.WrapFormat.Type = WordInterop.WdWrapType.wdWrapFront;
                floating.Width = 100;
                floating.Height = 60;
                var source = doc.ActiveWindow;
                var hwnd = new IntPtr(source.Hwnd);
                source.WindowState = WordInterop.WdWindowState.wdWindowStateNormal;
                source.View.Type = WordInterop.WdViewType.wdPrintView;
                source.View.Zoom.Percentage = 100;
                doc.Repaginate();
                using (var controller = new WordController(app)) {
                    if (waitForWarmup) {
                        var warmup = ControllerField<ViewerRuntime>(controller, "viewerRuntime").Warmup;
                        WaitUntil(() => warmup.IsCompleted);
                        Check(warmup.GetAwaiter().GetResult().Status == ViewerWarmupStatus.Completed, "Monitor fixture waits for completed WPF warmup");
                    }
                    // One controller/runtime and one Word window survive the entire round trip.
                    foreach (var screen in screens.Concat(new[] { screens[0] })) {
                        // Word handles WM_DPICHANGED by resizing after the move.
                        // Apply the fixture size again once that native resize has settled.
                        for (int placement = 0; placement < 2; placement++) {
                            DpiSetThreadContext(new IntPtr(-4));
                            try {
                                var work = screen.WorkingArea;
                                Check(DpiMoveWindow(hwnd, IntPtr.Zero, work.Left + 10, work.Top + 10,
                                    work.Width - 20, work.Height - 20, 0x0014),
                                    "Move/size Word on " + screen.DeviceName);
                            }
                            finally { DpiSetThreadContext(originalDpi); }
                            PumpViewer(250);
                        }
                        source.Activate();
                        PumpViewer(100);
                        Console.WriteLine("Word monitor=" + screen.DeviceName + " DPI=" + DpiGetWindowDpi(hwnd));
                        for (int repeat = 0; repeat < 2; repeat++) {
                            foreach (bool inline in new[] { true, false }) {
                                if (inline) {
                                    picture.Select();
                                }
                                else {
                                    floating.Select();
                                }
                                source.ScrollIntoView(inline ? (object)picture.Range : floating, true);
                                PumpViewer(100);
                                int selectedStart = app.Selection.Start, selectedEnd = app.Selection.End;
                                object target = inline ? (object)picture.Range : floating;
                                PositionDpiTestCursor(source, target);
                                DpiSetThreadContext(new IntPtr(-2)); // Office's incoming event callback.
                                var incoming = DpiGetThreadContext();
                                try {
                                    var range = inline ? picture.Range : floating.Anchor;
                                    if (!inline) {
                                        range.Expand(WordInterop.WdUnits.wdParagraph);
                                    }
                                    Check(PicturePosition.TryGet(source, range, inline, inline ? null : floating.ID.ToString()).HasValue,
                                        "Animation bounds available from System-aware caller");
                                    object[] arguments = { app.Selection, false };
                                    typeof(WordController).GetMethod("BeforeDoubleClick", BindingFlags.Instance | BindingFlags.NonPublic)
                                        .Invoke(controller, arguments);
                                    Check((bool)arguments[1], "Cross-DPI callback accepts picture: inline=" + inline + " repeat=" + repeat);
                                    Check(DpiContextsEqual(incoming, DpiGetThreadContext()), "Accepted callback restores DPI context before async startup");
                                }
                                finally { DpiSetThreadContext(originalDpi); }
                                WaitUntil(() => ControllerField<ViewerSession>(controller, "viewer") != null &&
                                    ControllerField<WordLens.Core.ImageSnapshot>(controller, "currentSnapshot") != null);
                                var viewer = ControllerField<ViewerSession>(controller, "viewer");
                                try {
                                    var viewerHandle = SessionRead(viewer, window => new System.Windows.Interop.WindowInteropHelper(window).Handle);
                                    Check(DpiMonitorFromWindow(viewerHandle, 2) == DpiMonitorFromWindow(hwnd, 2),
                                        "Preview uses current Word monitor");
                                    var previewBounds = SessionRead(viewer, window => {
                                        var previous = DpiSetThreadContext(new IntPtr(-4));
                                        try {
                                            Check(DpiGetWindowRect(viewerHandle, out DpiRect rect), "Read physical preview bounds");
                                            return rect;
                                        }
                                        finally { DpiSetThreadContext(previous); }
                                    });
                                    Check(previewBounds.Left == screen.Bounds.Left && previewBounds.Top == screen.Bounds.Top &&
                                        previewBounds.Right == screen.Bounds.Right && previewBounds.Bottom == screen.Bounds.Bottom,
                                        "Preview covers current monitor in physical pixels");
                                    CheckViewerMonitorScale(viewer, screen.Bounds, DpiGetWindowDpi(hwnd));
                                    SessionDo(viewer, window => window.Close());
                                    WaitUntil(() => viewer.Stopped.IsCompleted && ControllerField<ViewerSession>(controller, "viewer") == null);
                                    Check(app.Selection.Start == selectedStart && app.Selection.End == selectedEnd && TransitionWindowEnabled(hwnd),
                                        "Close restores source selection and enabled state");
                                }
                                finally { SessionClose(viewer); }
                            }
                        }
                        app.Selection.SetRange(0, 4);
                        PositionDpiTestCursor(source, app.Selection.Range);
                        DpiSetThreadContext(new IntPtr(-2));
                        try {
                            var incoming = DpiGetThreadContext();
                            object[] arguments = { app.Selection, false };
                            typeof(WordController).GetMethod("BeforeDoubleClick", BindingFlags.Instance | BindingFlags.NonPublic)
                                .Invoke(controller, arguments);
                            Check(!(bool)arguments[1] && DpiContextsEqual(incoming, DpiGetThreadContext()),
                                "Text double-click remains native and restores DPI context");
                        }
                        finally { DpiSetThreadContext(originalDpi); }
                    }
                }
            }
            finally {
                DpiSetThreadContext(originalDpi);
                doc?.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                app?.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                SynchronizationContext.SetSynchronizationContext(previousSynchronization);
                Directory.Delete(directory, true);
            }
        }

        private static void CheckViewerMonitorScale(ViewerSession viewer, System.Drawing.Rectangle screen, uint sourceDpi) {
            var settled = SessionRead(viewer, window => window.WaitForPresentationAsync(CancellationToken.None));
            WaitUntil(() => settled.IsCompleted);
            settled.GetAwaiter().GetResult();
            SessionDo(viewer, window => {
                var handle = new System.Windows.Interop.WindowInteropHelper(window).Handle;
                var matrix = System.Windows.PresentationSource.FromVisual(window).CompositionTarget.TransformToDevice;
                double expectedDpi = sourceDpi / 96.0;
                Check(DpiContextsEqual(DpiGetWindowContext(handle), new IntPtr(-4)) && DpiGetWindowDpi(handle) == sourceDpi,
                    "Preview HWND is PMv2 at source monitor DPI " + sourceDpi);
                Check(Math.Abs(matrix.M11 - expectedDpi) < .001 && Math.Abs(matrix.M22 - expectedDpi) < .001,
                    "WPF renders at current monitor DPI " + sourceDpi);
                Check(window.State.Scale == Math.Min(1, Math.Min(.9 * screen.Width / 200, .9 * screen.Height / 120)) && window.State.Rotation == 0,
                    "Initial image retains capped fit/100% rule after cross-monitor open");
                CheckViewerPhysicalImage(window, "initial presentation");
                var buttons = TransitionField<System.Collections.Generic.Dictionary<string, System.Windows.Controls.Button>>(window, "buttons");
                var monitor = new System.Windows.Rect(screen.Left, screen.Top, screen.Width, screen.Height);
                foreach (var entry in buttons) {
                    var button = entry.Value;
                    if (!button.IsVisible) {
                        continue;
                    }
                    var bounds = new System.Windows.Rect(button.PointToScreen(new System.Windows.Point()),
                        button.PointToScreen(new System.Windows.Point(button.ActualWidth, button.ActualHeight)));
                    Check(Math.Abs(bounds.Width - button.Width * expectedDpi) <= 1 &&
                        Math.Abs(bounds.Height - button.Height * expectedDpi) <= 1 && monitor.Contains(bounds),
                        "Toolbar button scales and fits monitor: " + entry.Key);
                    if (button.IsEnabled) {
                        var hit = window.InputHitTest(button.TranslatePoint(new System.Windows.Point(button.ActualWidth / 2, button.ActualHeight / 2), window)) as System.Windows.DependencyObject;
                        Check(hit != null && (ReferenceEquals(hit, button) || button.IsAncestorOf(hit)), "Toolbar hit target follows rendered button: " + entry.Key);
                    }
                }
            });
            void Click(string key) {
                SessionDo(viewer, window => FindVisual<System.Windows.Controls.Button>(window, key + "Button")
                    .RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent)));
                WaitUntil(() => SessionRead(viewer, window => !TransitionField<System.Windows.Media.RotateTransform>(window, "pictureRotation").HasAnimatedProperties));
            }
            Click("Actual");
            SessionDo(viewer, window => {
                Check(window.State.Scale == 1, "100% retains physical pixel scale");
                CheckViewerPhysicalImage(window, "100%");
            });
            Click("ZoomIn");
            SessionDo(viewer, window => {
                Check(Math.Abs(window.State.Scale - 1.2) < .0001, "Toolbar zoom uses fixed physical scale");
            });
            Click("Clockwise");
            SessionDo(viewer, window => CheckViewerPhysicalImage(window, "120% rotated"));
            Click("Fit");
            SessionDo(viewer, window => {
                Check(window.State.IsFit && Math.Abs(window.State.Scale - Math.Min(.9 * screen.Width / 120, .9 * screen.Height / 200)) < .001,
                    "Fit recomputes from physical viewport on current monitor");
                CheckViewerPhysicalImage(window, "fit rotated");
            });
        }

        private static void CheckViewerPhysicalImage(ViewerWindow window, string mode) {
            var canvas = FindVisual<System.Windows.Controls.Grid>(window, "ImageCanvas");
            var picture = FindVisual<System.Windows.Controls.Border>(window, "Picture");
            Check(picture.IsVisible && picture.Opacity == 1 && FindVisual<System.Windows.Controls.Canvas>(window, "TransitionCanvas").Children.Count == 0,
                "Settled normal image is visible with no stale animation layer: " + mode);
            var bounds = new System.Windows.Rect(picture.PointToScreen(new System.Windows.Point()),
                picture.PointToScreen(new System.Windows.Point(picture.ActualWidth, picture.ActualHeight)));
            bool rotated = window.State.Rotation % 180 != 0;
            double expectedWidth = (rotated ? 120 : 200) * window.State.Scale;
            double expectedHeight = (rotated ? 200 : 120) * window.State.Scale;
            var center = canvas.PointToScreen(new System.Windows.Point(canvas.ActualWidth / 2, canvas.ActualHeight / 2));
            Check(Math.Abs(bounds.Width - expectedWidth) <= 1 && Math.Abs(bounds.Height - expectedHeight) <= 1,
                "Physical image dimensions match pixels and scale: " + mode + " measured=" + bounds);
            Check(Math.Abs(bounds.Left + bounds.Width / 2 - center.X - window.State.X) <= 1 &&
                Math.Abs(bounds.Top + bounds.Height / 2 - center.Y - window.State.Y) <= 1,
                "Physical image center matches viewport: " + mode);
        }

        private static void PositionDpiTestCursor(WordInterop.Window source, object target) {
            using (var dpi = new WindowDpiContext(new IntPtr(source.Hwnd))) {
                source.GetPoint(out int x, out int y, out int width, out int height, target);
                Check(StartupSetCursorPos(x + width / 2, y + height / 2), "Place cursor on Word test target");
            }
        }
        [DllImport("user32.dll", EntryPoint = "SetWindowPos")] private static extern bool DpiMoveWindow(IntPtr window, IntPtr after, int x, int y, int width, int height, uint flags);
        [DllImport("user32.dll", EntryPoint = "GetDpiForWindow")] private static extern uint DpiGetWindowDpi(IntPtr window);
        [DllImport("user32.dll", EntryPoint = "MonitorFromWindow")] private static extern IntPtr DpiMonitorFromWindow(IntPtr window, uint flags);
    }
}