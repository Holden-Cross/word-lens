using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Threading;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void LocateScrollProbe() {
            string path = Path.Combine(Path.GetTempPath(), "WordLensLocate-" + Guid.NewGuid().ToString("N") + ".png");
            using (var image = new System.Drawing.Bitmap(200, 160)) {
                image.Save(path, System.Drawing.Imaging.ImageFormat.Png);
            }
            var app = new WordInterop.Application { Visible = true };
            var previous = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            try {
                LocateScrollTests(app, path);
            }
            finally {
                SynchronizationContext.SetSynchronizationContext(previous);
                app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                File.Delete(path);
            }
        }

        private static void LocateScrollTests(WordInterop.Application app, string path) {
            var steps = new LocateStepCache();
            foreach (string mode in new[] { "visible", "visible-below", "down", "up", "zoom", "disabled", "large", "invalid-before", "replaced", "cancel", "input", "inactive", "deleted", "boundary" }) {
                Console.WriteLine("Locate scroll scenario: " + mode);
                var doc = app.Documents.Add();
                try {
                    doc.Content.Text = "Start\r" + new string('\r', mode == "boundary" ? 0 : 100);
                    var target = doc.InlineShapes.AddPicture(path, false, true, doc.Range(doc.Content.End - 1, doc.Content.End - 1));
                    if (mode == "large") {
                        target.Height = 1400;
                    }
                    doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertBefore("\r" + new string('\r', 150) + "End\r");
                    var window = doc.ActiveWindow;
                    window.View.Type = WordInterop.WdViewType.wdPrintView;
                    window.View.Zoom.Percentage = mode == "zoom" ? 150 : 100;
                    doc.Repaginate();
                    if (mode == "up") {
                        window.ScrollIntoView(doc.Range(doc.Content.End - 2, doc.Content.End - 1), true);
                    }
                    else if (mode == "down") {
                        window.ScrollIntoView(doc.Range(0, 1), true);
                    }
                    else {
                        window.ScrollIntoView(target.Range, true);
                    }
                    if (mode == "visible-below") {
                        window.SmallScroll(Up: 10);
                    }
                    app.Activate();
                    CloseSetForegroundWindow(new IntPtr(window.Hwnd));
                    PumpViewer(100);
                    var range = target.Range.Duplicate;
                    var source = PictureSource.Capture(range, true);
                    var picture = new PictureIndexEntry { Range = range, Inline = true, DrawingId = source.DrawingId };
                    var anchor = LocateAnchor.Capture(picture);
                    picture.Dispose();
                    var operation = new LocateScroll(window, anchor, steps, Console.WriteLine);
                    using (operation) {
                        if (mode == "invalid-before" || mode == "replaced") {
                            int position = target.Range.Start;
                            target.Delete();
                            if (mode == "replaced") {
                                doc.InlineShapes.AddPicture(path, false, true, doc.Range(position, position));
                            }
                            operation.Start(true, () => true);
                            WaitUntil(() => operation.Completion.IsCompleted);
                            Check(operation.Outcome == "Invalid" && operation.ScrollCalls == 0 && operation.NativeGotoCalls == 0,
                                "Cached native reference does not rebind deleted or replaced image: " + mode);
                            Check(operation.Result.CancelReason == LocateCancelReason.SourceUnavailable,
                                "Invalid source has an explicit locate reason: " + mode);
                            continue;
                        }
                        var frames = new List<Tuple<double, double>>();
                        var visibleContent = new HashSet<int>();
                        bool interrupted = false;
                        bool active = true;
                        operation.Frame = (time, position) => {
                            frames.Add(Tuple.Create(time, position));
                            try {
                                window.GetPoint(out int frameX, out int frameY, out int frameW, out int frameH, target.Range);
                                visibleContent.Add(frameY);
                            }
                            catch (COMException) { }
                            if (!interrupted && (mode == "cancel" || mode == "input" || mode == "deleted" || mode == "inactive")) {
                                interrupted = true;
                                if (mode == "cancel") {
                                    operation.Cancel();
                                    operation.Cancel(LocateCancelReason.WindowChanged);
                                }
                                else if (mode == "input") {
                                    SendLocateTestInput(window);
                                }
                                else if (mode == "inactive") {
                                    active = false;
                                }
                                else {
                                    target.Delete();
                                }
                            }
                        };
                        string content = DocumentContent(doc.WordOpenXML);
                        bool saved = doc.Saved;
                        app.Activate();
                        CloseSetForegroundWindow(new IntPtr(window.Hwnd));
                        PumpViewer(100);
                        operation.Start(mode != "disabled", () => active, () => LocateCancelReason.WindowChanged);
                        WaitUntil(() => operation.Completion.IsCompleted);
                        operation.Completion.GetAwaiter().GetResult();
                        if (mode == "cancel" || mode == "input" || mode == "deleted" || mode == "inactive") {
                            int count = frames.Count;
                            PumpViewer(80);
                            Check(interrupted && frames.Count == count, "Interruption stops subsequent animation frames: " + mode);
                            var expectedReason = mode == "cancel" ? LocateCancelReason.ControllerStopped :
                                mode == "input" ? LocateCancelReason.UserInput :
                                mode == "inactive" ? LocateCancelReason.WindowChanged : LocateCancelReason.SourceUnavailable;
                            Check(operation.Result.Outcome == "Canceled" && operation.Result.CancelReason == expectedReason,
                                "Locate result preserves interruption reason: " + mode);
                            Check(TransitionWindowEnabled(new IntPtr(window.Hwnd)), "Interrupted locate leaves Word enabled: " + mode);
                            if (mode == "input") {
                                Check(doc.Saved == saved && DocumentContent(doc.WordOpenXML) == content,
                                    "Input cancellation preserves document content and saved state");
                            }
                            if (mode == "input" || mode == "inactive") {
                                string failure = null;
                                try {
                                    CheckLocateCompleted(operation.Result, mode);
                                }
                                catch (Exception ex) { failure = ex.Message; }
                                Check(failure != null && failure.Contains("CancelReason=" + expectedReason) && failure.Contains("Do not interact with the computer during Word desktop tests"),
                                    "Interrupted desktop assertion explains the cause: " + mode);
                            }
                            continue;
                        }
                        CheckLocateCompleted(operation.Result, mode);
                        window.GetPoint(out int x, out int y, out int width, out int height, target.Range);
                        var viewport = SourceViewport.Viewport(window).Value;
                        var actualPicture = PicturePosition.TryGet(window, target.Range, true, source.DrawingId);
                        double pictureCenter = actualPicture.HasValue ? actualPicture.Value.Top + actualPicture.Value.Height / 2 : y + height / 2.0;
                        double error = pictureCenter - viewport.Top - viewport.Height / 2;
                        Console.WriteLine("Locate final error=" + error + " frames=" + frames.Count + " minUnit=" + operation.MinimumScrollPixels);
                        Check(mode == "boundary" ? SourceViewport.IsVisible(window, target.Range) : Math.Abs(error) <= operation.MinimumScrollPixels + 2,
                            "Locate centers image within native scroll precision: " + mode);
                        Check(app.Selection.Start == target.Range.Start && app.Selection.End == target.Range.End && doc.Saved == saved &&
                            DocumentContent(doc.WordOpenXML) == content, "Locate selects exact instance without changing document: " + mode);
                        if (mode == "disabled") {
                            Check(frames.Count == 0, "Disabled animation centers immediately");
                        }
                        Check(operation.XmlExports == 0 && operation.NativeGotoCalls <= 1 && operation.CorrectionCalls <= 2, "Locate uses zero XML and bounded native calls: " + mode);
                        if ((mode == "up" || mode == "down") && !operation.Degraded) {
                            Check(frames.Count >= 2 && visibleContent.Count >= 2, "Animation shows intermediate document contents: " + mode);
                            double direction = Math.Sign(frames.Last().Item2 - frames.First().Item2);
                            Check(frames.Zip(frames.Skip(1), (a, b) => (b.Item2 - a.Item2) * direction >= 0).All(value => value),
                                "Short native animation moves monotonically without reversal: " + mode);
                            // Two or three integer-line steps cannot reliably measure
                            // velocity: scheduling noise is larger than the last step.
                            if (frames.Count >= 6) {
                                var first = frames.First();
                                var middle = frames[frames.Count / 2];
                                var last = frames.Last();
                                double early = Math.Abs(middle.Item2 - first.Item2) / (middle.Item1 - first.Item1);
                                double late = Math.Abs(last.Item2 - middle.Item2) / (last.Item1 - middle.Item1);
                                Check(early > late, "Long enough native animation decelerates: " + mode);
                            }
                        }
                        if (mode == "visible") {
                            var centeredRange = target.Range.Duplicate;
                            var centered = new PictureIndexEntry { Range = centeredRange, Inline = true, DrawingId = PictureSource.Capture(centeredRange, true).DrawingId };
                            var repeatedAnchor = LocateAnchor.Capture(centered);
                            centered.Dispose();
                            using (var repeated = new LocateScroll(window, repeatedAnchor, steps, Console.WriteLine)) {
                                int repeatedFrames = 0;
                                repeated.Frame = (time, position) => repeatedFrames++;
                                repeated.Start(true, () => true);
                                WaitUntil(() => repeated.Completion.IsCompleted);
                                CheckLocateCompleted(repeated.Result, "already-centered");
                                Check(repeatedFrames == 0, "Already centered target does not manufacture movement");
                            }
                        }
                    }
                }
                finally { doc.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges); }
            }
        }

        private static void SendLocateTestInput(WordInterop.Window window) {
            Check(CloseForegroundWindow() == new IntPtr(window.Hwnd), "Word is foreground before test input");
            // Shift alone changes no document content; use real input to exercise the hook.
            var inputs = new[] {
                new LocateTestInput { Type = 1, Keyboard = new LocateTestKeyboard { VirtualKey = 0x10 } },
                new LocateTestInput { Type = 1, Keyboard = new LocateTestKeyboard { VirtualKey = 0x10, Flags = 2 } }
            };
            Check(SendLocateInput((uint)inputs.Length, inputs, Marshal.SizeOf(typeof(LocateTestInput))) == inputs.Length,
                "Native test input delivered");
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct LocateTestKeyboard {
            public ushort VirtualKey, Scan;
            public uint Flags, Time;
            public UIntPtr ExtraInfo;
        }
        [StructLayout(LayoutKind.Explicit)]
        private struct LocateTestInputUnion {
            [FieldOffset(0)] public LocateTestKeyboard Keyboard;
            // INPUT's union is sized for MOUSEINPUT on both x86 and x64.
            [FieldOffset(0)] public LocateTestMouse Mouse;
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct LocateTestMouse {
            public int X, Y;
            public uint Data, Flags, Time;
            public UIntPtr ExtraInfo;
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct LocateTestInput {
            public uint Type;
            public LocateTestInputUnion Data;
            public LocateTestKeyboard Keyboard {
                set {
                    Data.Keyboard = value;
                }
            }
        }
        [DllImport("user32.dll", EntryPoint = "SendInput", SetLastError = true)]
        private static extern uint SendLocateInput(uint count, LocateTestInput[] inputs, int size);
    }
}