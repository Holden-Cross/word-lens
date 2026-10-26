using System;
using System.IO;
using System.Runtime.InteropServices;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void WordTransitionTests(bool foregroundTest = false) {
            string directory = Path.Combine(Path.GetTempPath(), "WordLensTransition-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            WordInterop.Application app = null;
            WordInterop.Document doc = null;
            try {
                string path = Path.Combine(directory, "image.png");
                using (var image = new System.Drawing.Bitmap(200, 160)) {
                    image.Save(path, System.Drawing.Imaging.ImageFormat.Png);
                }
                app = new WordInterop.Application { Visible = true };
                doc = app.Documents.Add();
                var picture = doc.InlineShapes.AddPicture(path, false, true, doc.Range(0, 0));
                var table = doc.Tables.Add(doc.Range(doc.Content.End - 1, doc.Content.End - 1), 1, 1);
                var inTable = doc.InlineShapes.AddPicture(path, false, true, table.Cell(1, 1).Range);
                var floating = doc.Shapes.AddPicture(path, false, true, Left: 250, Top: 10, Anchor: picture.Range);
                floating.WrapFormat.Type = WordInterop.WdWrapType.wdWrapFront;
                var window = doc.ActiveWindow;
                window.View.Type = WordInterop.WdViewType.wdPrintView;
                window.View.Zoom.Percentage = 100;
                app.Selection.SetRange(0, 0);
                doc.Repaginate();
                PumpViewer(500);
                int selection = app.Selection.Start, vertical = window.VerticalPercentScrolled;
                bool saved = doc.Saved;
                var original = picture.Range.Duplicate;
                var inlineBounds = PicturePosition.TryGet(window, original, true, null);
                window.GetPoint(out int left, out int top, out int width, out int height, original);
                Check(inlineBounds.HasValue, "Visible inline target available: " + left + "," + top + "," + width + "," + height + " points=" + picture.Width + "," + picture.Height);
                object exactHit = window.RangeFromPoint(left + width / 2, top + height / 2);
                window.GetPoint(out int exactLeft, out int exactTop, out int exactWidth, out int exactHeight, exactHit);
                Check(Math.Abs(inlineBounds.Value.Left - exactLeft) <= 2 && Math.Abs(inlineBounds.Value.Top - exactTop) <= 2 &&
                    Math.Abs(inlineBounds.Value.Height - exactHeight) <= 2 && Math.Abs(inlineBounds.Value.Width - exactWidth) <= 2,
                    "Inline target matches actual picture instead of text line bounds");
                if (Marshal.IsComObject(exactHit)) {
                    Marshal.ReleaseComObject(exactHit);
                }
                Check(PicturePosition.TryGet(window, inTable.Range, true, null).HasValue, "Visible table picture target available");
                picture.PictureFormat.CropLeft = 20;
                Check(PicturePosition.TryGet(window, original, true, null).HasValue, "Cropped layout target available");
                var anchor = floating.Anchor.Duplicate;
                anchor.Expand(WordInterop.WdUnits.wdParagraph);
                string id = floating.ID.ToString(System.Globalization.CultureInfo.InvariantCulture);
                Check(PicturePosition.TryGet(window, anchor, false, id).HasValue, "Floating target resolved by instance ID");
                Check(!PicturePosition.TryGet(window, anchor, false, "999999").HasValue, "Missing floating instance falls back");
                floating.Rotation = 90;
                Check(!PicturePosition.TryGet(window, anchor, false, id).HasValue, "Rotated floating target falls back");
                floating.Rotation = 0;
                floating.Flip(Microsoft.Office.Core.MsoFlipCmd.msoFlipHorizontal);
                Check(!PicturePosition.TryGet(window, anchor, false, id).HasValue, "Flipped floating target falls back");
                floating.Flip(Microsoft.Office.Core.MsoFlipCmd.msoFlipHorizontal);
                int beforeSelection = app.Selection.Start, beforeScroll = window.VerticalPercentScrolled;
                string before = DocumentContent(doc.WordOpenXML);
                saved = doc.Saved;
                PicturePosition.TryGet(window, original, true, null);
                PicturePosition.TryGet(window, anchor, false, id);
                Check(app.Selection.Start == beforeSelection && window.VerticalPercentScrolled == beforeScroll && doc.Saved == saved &&
                    DocumentContent(doc.WordOpenXML) == before, "Target lookup leaves selection, scroll, content and saved state unchanged");
                foreach (string mode in new[] { "return", "fade", "disabled", "forced" }) {
                    WordTransitionSession(app, doc, original, mode, foregroundTest);
                }
                WordMissingSourceCloseTests(app);
                SourceViewportTests(app, path);
                WordZoomTransitionTests(app, directory);
                var tail = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                tail.InsertBefore(new string('\r', 200));
                var offscreen = doc.InlineShapes.AddPicture(path, false, true, doc.Range(doc.Content.End - 1, doc.Content.End - 1));
                doc.Repaginate();
                window.VerticalPercentScrolled = 0;
                Check(!PicturePosition.TryGet(window, offscreen.Range, true, null).HasValue, "Offscreen image falls back without scrolling");
                Check(window.VerticalPercentScrolled == 0, "Offscreen query does not scroll");
                floating.Top = -100;
                Check(!PicturePosition.TryGet(window, anchor, false, id).HasValue, "Partially clipped floating image falls back");
                picture.Delete();
                Check(!PicturePosition.TryGet(window, original, true, null).HasValue, "Deleted inline instance falls back");
                Marshal.ReleaseComObject(original);
                Marshal.ReleaseComObject(anchor);
            }
            finally {
                if (doc != null) {
                    doc.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }
                if (app != null) {
                    app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }
                Directory.Delete(directory, true);
            }
        }
        private static void WordMissingSourceCloseTests(WordInterop.Application app) {
            var flags = System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic;
            foreach (string mode in new[] { "missing-source", "quit" }) {
                using (var controller = new WordController(app)) {
                    var viewer = TestSession(controller);
                    int before = 0;
                    SetControllerField(controller, "viewer", viewer);
                    SetControllerField(controller, "sourceDisabled", true);
                    SessionDo(viewer, w => { w.AnimationOverride = true; w.BeforeFinalClose += () => System.Threading.Interlocked.Increment(ref before); });
                    try {
                        SessionDo(viewer, w => w.Close());
                        typeof(WordController).GetMethod(mode == "quit" ? "Quit" : "CheckSource", flags).Invoke(controller, null);
                        WaitUntil(() => viewer.Stopped.IsCompleted);
                        PumpViewer(20);
                        Check(before == 1 && !ControllerField<bool>(controller, "sourceDisabled"),
                            "Immediate close safely skips missing source and notifies once: " + mode);
                        Check(ControllerField<WordLens.Viewer.ViewerSession>(controller, "viewer") == null,
                            "Missing-source close clears session: " + mode);
                        if (mode == "quit") {
                            Check(ControllerField<bool>(controller, "exiting") && ControllerField<bool>(controller, "disposed"),
                                "Quit path disposes controller without activating missing source");
                        }
                    }
                    finally { SessionClose(viewer); }
                }
            }
        }
        private static void WordTransitionSession(WordInterop.Application app, WordInterop.Document doc, WordInterop.Range range, string mode, bool foregroundTest) {
            var previousContext = System.Threading.SynchronizationContext.Current;
            System.Threading.SynchronizationContext.SetSynchronizationContext(new System.Windows.Threading.DispatcherSynchronizationContext());
            var background = new System.Windows.Window { Title = "WordLens close regression background", Width = 320, Height = 200 };
            using (var trace = foregroundTest ? new CloseForegroundTrace() : null)
            using (var controller = new WordController(app)) {
                try {
                    Guid session = Guid.NewGuid();
                    var source = doc.ActiveWindow;
                    if (foregroundTest) {
                        background.Show();
                        background.Activate();
                        source.Activate();
                    }
                    SetControllerField(controller, "source", source);
                    SetControllerField(controller, "document", doc);
                    SetControllerField(controller, "hwnd", new IntPtr(source.Hwnd));
                    SetControllerField(controller, "session", session);
                    SetControllerField(controller, "pending", true);
                    SetControllerField(controller, "horizontal", source.HorizontalPercentScrolled);
                    SetControllerField(controller, "initialRange", range.Duplicate);
                    SetControllerField(controller, "initialInline", true);
                    SetControllerField(controller, "initialBounds", PicturePosition.TryGet(source, range, true, null));
                    var snapshot = PictureSource.Capture(range, true).Read(session, "initial", true);
                    typeof(WordController).GetMethod("Open", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)
                        .Invoke(controller, new object[] { session, snapshot, null });
                    WaitUntil(() => ControllerField<WordLens.Core.ImageSnapshot>(controller, "currentSnapshot") != null);
                    var viewer = ControllerField<WordLens.Viewer.ViewerSession>(controller, "viewer");
                    int delivered = 0;
                    var post = typeof(WordController).GetMethod("OnWord", System.Reflection.BindingFlags.Instance | System.Reflection.BindingFlags.NonPublic);
                    int currentVersion = ControllerField<int>(controller, "requestVersion");
                    foreach (var identity in new[] { Tuple.Create(Guid.NewGuid(), currentVersion), Tuple.Create(session, currentVersion - 1) }) {
                        var rejected = (System.Threading.Tasks.Task)post.Invoke(controller,
                            new object[] { identity.Item1, identity.Item2, new Action(() => delivered++) });
                        WaitUntil(() => rejected.IsCompleted);
                        rejected.GetAwaiter().GetResult();
                    }
                    Check(delivered == 0, "Cross-thread commands reject stale session and image versions");
                    SessionDo(viewer, w => w.AnimationOverride = mode != "disabled");
                    var viewerHandle = SessionRead(viewer, w => new System.Windows.Interop.WindowInteropHelper(w).Handle);
                    var backgroundHandle = new System.Windows.Interop.WindowInteropHelper(background).Handle;
                    if (foregroundTest) {
                        SessionDo(viewer, w => { w.Title = "WordLens close focus regression " + mode; w.Activate(); });
                        CloseSetForegroundWindow(viewerHandle);
                        Console.WriteLine("Waiting for foreground test window: " + mode);
                        var wait = System.Diagnostics.Stopwatch.StartNew();
                        while (CloseForegroundWindow() != viewerHandle && wait.ElapsedMilliseconds < 60000) {
                            PumpViewer(50);
                        }
                        PumpViewer(50);
                        Check(CloseForegroundWindow() == viewerHandle, "Preview is foreground before closing: " + mode);
                    }
                    Check(PicturePosition.TryGet(source, range, true, null).HasValue, "Current target remains queryable under owned preview with Word disabled");
                    Check(!TransitionWindowEnabled(new IntPtr(source.Hwnd)), "Word source disabled during preview");
                    int beforeClose = 0;
                    SessionDo(viewer, w => w.BeforeFinalClose += () => {
                        beforeClose++;
                        Check(TransitionWindowEnabled(new System.Windows.Interop.WindowInteropHelper(w).Owner) && CloseIsWindow(viewerHandle),
                            "Source reenabled before preview HWND destruction: " + mode);
                        if (foregroundTest) {
                            Check(CloseForegroundWindow() == viewerHandle, "Enabling source does not activate it early: " + mode);
                        }
                    });
                    if (mode == "fade") {
                        SessionDo(viewer, w => w.CloseTargetRequestedAsync = token => System.Threading.Tasks.Task.FromResult<System.Windows.Rect?>(null));
                    }
                    trace?.Windows.Clear();
                    trace?.Details.Clear();
                    SessionDo(viewer, w => w.Close());
                    PumpViewer(30);
                    if (mode != "disabled") {
                        Check(viewer.IsClosing && ControllerField<System.Threading.CancellationTokenSource>(controller, "cancellation").IsCancellationRequested &&
                            !TransitionWindowEnabled(new IntPtr(source.Hwnd)) && beforeClose == 0,
                            "Closing keeps Word disabled until final handoff: " + mode);
                    }
                    if (mode == "forced") {
                        viewer.CloseImmediately();
                    }
                    WaitUntil(() => viewer.Stopped.IsCompleted && ControllerField<WordLens.Viewer.ViewerSession>(controller, "viewer") == null);
                    Check(ControllerField<WordLens.Viewer.ViewerSession>(controller, "viewer") == null &&
                        TransitionWindowEnabled(new IntPtr(source.Hwnd)) && ControllerField<System.Collections.IList>(controller, "pictures").Count == 0,
                        "Animated session restores Word and releases tracking ranges");
                    Check(beforeClose == 1, "Final-close handoff runs once: " + mode);
                    if (foregroundTest) {
                        Check(CloseForegroundWindow() == new IntPtr(source.Hwnd), "Close returns foreground directly to source: " + mode);
                        Check(!trace.Windows.Contains(backgroundHandle) && trace.Windows.TrueForAll(h => h == IntPtr.Zero || h == viewerHandle || h == new IntPtr(source.Hwnd)),
                            "Foreground events contain no intermediate unrelated window: " + mode + " viewer=" + viewerHandle +
                            " source=" + source.Hwnd + " background=" + backgroundHandle + " events=" + string.Join(",", trace.Details));
                    }
                }
                finally {
                    SessionClose(ControllerField<WordLens.Viewer.ViewerSession>(controller, "viewer"));
                    background.Close();
                    System.Threading.SynchronizationContext.SetSynchronizationContext(previousContext);
                }
            }
        }
        [DllImport("user32.dll", EntryPoint = "IsWindowEnabled")]
        private static extern bool TransitionWindowEnabled(IntPtr hwnd);
    }
}