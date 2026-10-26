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
                foreach (string mode in new[] { "growth", "offscreen", "table", "floating", "partial", "deleted", "navigate" }) {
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
                        if (mode == "floating") {
                            doc.Content.Text = new string('\r', 50) + "Anchor\r";
                            range = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                        }
                        if (mode == "table") {
                            range = doc.Tables.Add(range, 1, 1).Cell(1, 1).Range;
                        }
                        var picture = mode == "floating" ? null : doc.InlineShapes.AddPicture(imagePath, false, true, range);
                        WordInterop.Shape floating = null;
                        if (mode == "floating") {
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
                        original.Select();
                        window.ScrollIntoView(floating != null ? (object)floating : original, true);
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
                            SetControllerField(controller, "initialRange", original.Duplicate);
                            SetControllerField(controller, "initialInline", floating == null);
                            string id = floating?.ID.ToString(System.Globalization.CultureInfo.InvariantCulture);
                            SetControllerField(controller, "initialDrawingId", id);
                            var snapshot = PictureSource.Capture(original, floating == null, id).Read(session, "initial", floating == null);
                            typeof(WordController).GetMethod("Open", BindingFlags.Instance | BindingFlags.NonPublic)
                                .Invoke(controller, new object[] { session, snapshot, null });
                            WaitUntil(() => ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                            var viewer = ControllerField<ViewerSession>(controller, "viewer");
                            try {
                                if (mode == "navigate") {
                                    WaitUntil(() => ControllerField<bool>(controller, "indexReady"));
                                    typeof(WordController).GetMethod("Navigate", BindingFlags.Instance | BindingFlags.NonPublic)
                                        .Invoke(controller, new object[] { 1 });
                                    WaitUntil(() => ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                                    Check(ControllerField<int>(controller, "currentIndex") == 1, "Viewport fixture navigates to another image");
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
                                if (mode == "deleted") {
                                    picture.Delete();
                                }
                                bool visible = mode != "deleted" && SourceViewport.IsVisible(window, target);
                                int top = 0;
                                if (visible) {
                                    window.GetPoint(out int x, out top, out int w, out int h, target);
                                }
                                int selectionStart = app.Selection.Start, selectionEnd = app.Selection.End;
                                string content = DocumentContent(doc.WordOpenXML);
                                bool saved = doc.Saved;
                                SessionClose(viewer);
                                Check(ControllerField<ViewerSession>(controller, "viewer") == null && TransitionWindowEnabled(new IntPtr(window.Hwnd)),
                                    "Viewport close cleans session and enables Word: " + mode);
                                if (mode != "deleted") {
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
            }
            finally { SynchronizationContext.SetSynchronizationContext(previous); }
        }

        [DllImport("user32.dll", EntryPoint = "GetWindowThreadProcessId")]
        private static extern uint ViewportWindowProcess(IntPtr window, out uint processId);
    }
}