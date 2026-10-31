using System;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Threading;
using WordLens.Core;
using WordLens.Viewer;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void SourceViewportProbe() {
            string path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "WordLensViewport-" + Guid.NewGuid().ToString("N") + ".png");
            using (var image = new System.Drawing.Bitmap(200, 160)) {
                image.Save(path, System.Drawing.Imaging.ImageFormat.Png);
            }
            var app = new WordInterop.Application { Visible = true };
            try {
                SourceViewportTests(app, path);
            }
            finally {
                try {
                    app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }
                finally { System.IO.File.Delete(path); }
            }
        }

        private static void SourceViewportTests(WordInterop.Application app, string imagePath) {
            var previous = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            try {
                foreach (string mode in new[] { "growth", "offscreen", "table", "floating", "partial", "deleted", "navigate", "locate", "locate-table", "locate-floating", "locate-deleted" }) {
                    bool locate = mode.StartsWith("locate", StringComparison.Ordinal);
                    bool locateDeleted = mode == "locate-deleted";
                    Console.WriteLine("Viewport scenario: " + mode);
                    var doc = app.Documents.Add();
                    ViewportWindowProcess(new IntPtr(doc.ActiveWindow.Hwnd), out uint wordProcessId);
                    using var wordProcess = System.Diagnostics.Process.GetProcessById((int)wordProcessId);
                    using var watchdog = new System.Threading.Timer(_ => {
                        Console.Error.WriteLine("Viewport scenario timed out: " + mode);
                        try {
                            if (!wordProcess.HasExited) {
                                wordProcess.Kill();
                            }
                        }
                        catch (InvalidOperationException) { }
                    }, null, 30000, Timeout.Infinite);
                    WordInterop.Range original = null;
                    try {
                        var range = doc.Range(0, 0);
                        if (mode == "floating" || mode == "locate-floating") {
                            doc.Content.Text = new string('\r', 50) + "Anchor\r";
                            range = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                        }
                        if (mode == "table" || mode == "locate-table") {
                            range = doc.Tables.Add(range, 1, 1).Cell(1, 1).Range;
                        }
                        var picture = (mode == "floating" || mode == "locate-floating") ? null : doc.InlineShapes.AddPicture(imagePath, false, true, range);
                        WordInterop.Shape floating = null;
                        if (mode == "floating" || mode == "locate-floating") {
                            floating = doc.Shapes.AddPicture(imagePath, false, true, Left: 180, Top: 10, Anchor: range);
                            floating.WrapFormat.Type = WordInterop.WdWrapType.wdWrapFront;
                            floating.Rotation = 15;
                            floating.Flip(Microsoft.Office.Core.MsoFlipCmd.msoFlipHorizontal);
                        }
                        if (floating == null) {
                            doc.Range(0, 0).InsertBefore(new string('\r', 50));
                        }
                        original = floating != null ? floating.Anchor.Duplicate : picture.Range.Duplicate;
                        if (floating != null) {
                            original.Expand(WordInterop.WdUnits.wdParagraph);
                        }
                        var tail = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                        tail.InsertBefore("\r" + new string('\r', 200) + "Last page\r");
                        var last = doc.InlineShapes.AddPicture(imagePath, false, true, doc.Range(doc.Content.End - 1, doc.Content.End - 1));
                        var window = doc.ActiveWindow;
                        Console.WriteLine("Viewport fixture created: " + mode);
                        window.View.Type = WordInterop.WdViewType.wdPrintView;
                        window.View.Zoom.Percentage = 100;
                        doc.Repaginate();
                        var openingRange = locate ? last.Range : original;
                        bool openingInline = locate || floating == null;
                        openingRange.Select();
                        window.ScrollIntoView(locate ? (object)openingRange : floating != null ? (object)floating : original, true);
                        PumpViewer(200);
                        using (var controller = new WordController(app)) {
                            Guid session = Guid.NewGuid();
                            SetControllerField(controller, "source", window);
                            SetControllerField(controller, "document", doc);
                            SetControllerField(controller, "hwnd", new IntPtr(window.Hwnd));
                            SetControllerField(controller, "session", session);
                            SetControllerField(controller, "pending", true);
                            SetControllerField(controller, "horizontal", window.HorizontalPercentScrolled);
                            SetControllerField(controller, "selection", app.Selection.Range.Duplicate);
                            SetControllerField(controller, "initialRange", openingRange.Duplicate);
                            SetControllerField(controller, "initialInline", openingInline);
                            string id = locate ? null : floating?.ID.ToString(System.Globalization.CultureInfo.InvariantCulture);
                            var captured = PictureSource.Capture(openingRange, openingInline, id);
                            id = captured.DrawingId;
                            SetControllerField(controller, "initialDrawingId", id);
                            var snapshot = captured.Read(session, "initial", openingInline);
                            typeof(WordController).GetMethod("Open", BindingFlags.Instance | BindingFlags.NonPublic)
                                .Invoke(controller, new object[] { session, snapshot, null });
                            WaitUntil(() => ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                            var viewer = ControllerField<ViewerSession>(controller, "viewer");
                            try {
                                if (mode == "navigate" || locate) {
                                    WaitUntil(() => ControllerField<bool>(controller, "indexReady"));
                                    typeof(WordController).GetMethod("Navigate", BindingFlags.Instance | BindingFlags.NonPublic)
                                        .Invoke(controller, new object[] { locate ? -1 : 1 });
                                    WaitUntil(() => ControllerField<PictureIndexEntry>(controller, "shownPicture") != null);
                                    Check(ControllerField<int>(controller, "currentIndex") == (locate ? 0 : 1), "Viewport fixture navigates to another image");
                                }
                                object target = floating != null ? (object)floating : original;
                                int percent = window.VerticalPercentScrolled;
                                if (mode == "growth") {
                                    doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertBefore(new string('\r', 2400));
                                    doc.Repaginate();
                                    PumpViewer(200);
                                    Check(window.VerticalPercentScrolled != percent, "Pagination changes scroll percentage while original content stays visible");
                                }
                                if (mode == "offscreen") {
                                    typeof(WordController).GetMethod("EnableSource", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(controller, null);
                                    SessionDo(viewer, w => w.Hide());
                                    window.Activate();
                                    window.ScrollIntoView(last.Range, true);
                                    app.ScreenRefresh();
                                    PumpViewer(100);
                                    Check(!SourceViewport.IsVisible(window, target), "Original image is offscreen before close");
                                }
                                if (mode == "partial") {
                                    // A picture taller than the viewport is necessarily partially visible.
                                    picture.Height = 1400;
                                    window.ScrollIntoView(picture.Range, true);
                                    Check(SourceViewport.IsVisible(window, original), "Partial image counts as visible");
                                    Check(!PicturePosition.TryGet(window, original, true, null).HasValue, "Partial image is ineligible for animation");
                                }
                                if (mode == "deleted" || locateDeleted) {
                                    picture.Delete();
                                }
                                bool visible = mode != "deleted" && !locateDeleted && SourceViewport.IsVisible(window, target);
                                int top = 0;
                                if (visible) {
                                    window.GetPoint(out int x, out top, out int w, out int h, target);
                                }
                                int selectionStart = app.Selection.Start, selectionEnd = app.Selection.End;
                                string content = DocumentContent(doc.WordOpenXML);
                                bool saved = doc.Saved;
                                if (locate) {
                                    SessionDo(viewer, w => {
                                        w.AnimationOverride = true;
                                        var button = FindVisual<System.Windows.Controls.Button>(w, "LocateButton");
                                        button.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
                                        button.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
                                    });
                                    if (locateDeleted) {
                                        WaitUntil(() => viewer.Stopped.IsCompleted && ControllerField<ViewerSession>(controller, "viewer") == null);
                                        Check(TransitionWindowEnabled(new IntPtr(window.Hwnd)), "Invalid locate closes safely and reenables Word");
                                    }
                                    else {
                                        WaitUntil(() => viewer.Stopped.IsCompleted && ControllerField<ViewerSession>(controller, "viewer") == null);
                                        WaitUntil(() => ControllerField<System.Threading.Tasks.Task>(controller, "locateCompletion").IsCompleted);
                                        CheckLocateCompleted(ControllerField<LocateResult>(controller, "lastLocateResult"), mode);
                                        Check(SourceViewport.IsVisible(window, target), "Locate brings current picture into view: " + mode);
                                        window.GetPoint(out int locateX, out int locateY, out int locateWidth, out int locateHeight, target);
                                        var locateViewport = SourceViewport.Viewport(window).Value;
                                        Check(Math.Abs(locateY + locateHeight / 2.0 - locateViewport.Top - locateViewport.Height / 2) <= 30,
                                            "Toolbar locate centers current picture in Word: " + mode);
                                        Check(floating != null ? app.Selection.Type == WordInterop.WdSelectionType.wdSelectionShape && app.Selection.ShapeRange[1].ID == floating.ID :
                                            app.Selection.Start == original.Start && app.Selection.End == original.End,
                                            "Locate selects the current instance after index cleanup: " + mode);
                                        Check(doc.Saved == saved && DocumentContent(doc.WordOpenXML) == content &&
                                            ControllerField<LocateAnchor>(controller, "shownLocateAnchor") == null,
                                            "Locate preserves document and releases target anchor: " + mode);
                                        Check(TransitionWindowEnabled(new IntPtr(window.Hwnd)), "Locate reenables Word: " + mode);
                                        continue;
                                    }
                                }
                                SessionClose(viewer);
                                Check(ControllerField<ViewerSession>(controller, "viewer") == null && TransitionWindowEnabled(new IntPtr(window.Hwnd)),
                                    "Viewport close cleans session and enables Word: " + mode);
                                if (mode != "deleted" && !locateDeleted) {
                                    Check(SourceViewport.IsVisible(window, target), "Close returns to original image: " + mode);
                                    if (visible) {
                                        window.GetPoint(out int x, out int afterTop, out int w, out int h, target);
                                        Check(Math.Abs(afterTop - top) <= 2, "Visible content is not scrolled on close: " + mode);
                                    }
                                }
                                else {
                                    Check(SourceViewport.IsVisible(window, app.Selection.Range), "Deleted picture falls back to original selection");
                                }
                                Check(app.Selection.Start == selectionStart && app.Selection.End == selectionEnd && doc.Saved == saved &&
                                    DocumentContent(doc.WordOpenXML) == content, "Viewport restoration preserves selection/content/save state: " + mode);
                            }
                            finally { SessionClose(viewer); }
                        }
                    }
                    finally {
                        if (original != null) {
                            Marshal.ReleaseComObject(original);
                        }
                        doc.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                    }
                }
                LocateScrollTests(app, imagePath);
            }
            finally { SynchronizationContext.SetSynchronizationContext(previous); }
        }

        [DllImport("user32.dll", EntryPoint = "GetWindowThreadProcessId")]
        private static extern uint ViewportWindowProcess(IntPtr window, out uint processId);

        private static void CheckLocateCompleted(LocateResult result, string mode) {
            if (result == null) {
                throw new Exception("Locate result missing: " + mode);
            }
            if (result.Outcome != "Completed") {
                bool interrupted = result.CancelReason == LocateCancelReason.UserInput || result.CancelReason == LocateCancelReason.WindowChanged;
                throw new Exception("Locate did not complete: " + mode + " Outcome=" + result.Outcome + " CancelReason=" + result.CancelReason +
                    (interrupted ? ". Do not interact with the computer during Word desktop tests (switching windows, clicking, scrolling, or typing)." : ""));
            }
            Check(result.CancelReason == LocateCancelReason.None, "Locate completed without interruption: " + mode);
        }
    }
}