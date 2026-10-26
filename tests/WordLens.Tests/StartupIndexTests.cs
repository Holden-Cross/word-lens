using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Media;
using System.Windows.Threading;
using WordLens.Core;
using WordLens.Viewer;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void StartupIndexProbe() {
            string directory = Path.Combine(Path.GetTempPath(), "WordLensStartup-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            WordInterop.Application app = null;
            WordInterop.Document doc = null;
            var previous = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            try {
                string imagePath = Path.Combine(directory, "image.png");
                // Nontrivial media makes actual Word XML serialization measurable.
                using (var image = new System.Drawing.Bitmap(320, 240)) {
                    var random = new Random(128);
                    for (int y = 0; y < image.Height; y++) {
                        for (int x = 0; x < image.Width; x++) {
                            image.SetPixel(x, y, System.Drawing.Color.FromArgb(random.Next(256), random.Next(256), random.Next(256)));
                        }
                    }

                    image.Save(imagePath, System.Drawing.Imaging.ImageFormat.Png);
                }
                app = new WordInterop.Application { Visible = true };
                doc = app.Documents.Add();
                for (int i = 0; i < 128; i++) {
                    var tail = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                    tail.InsertBefore("\r");
                    doc.InlineShapes.AddPicture(imagePath, false, true, doc.Range(doc.Content.End - 1, doc.Content.End - 1));
                }
                doc.ActiveWindow.View.Type = WordInterop.WdViewType.wdPrintView;
                doc.ActiveWindow.View.Zoom.Percentage = 100;
                doc.Repaginate();
                app.Selection.SetRange(0, 0);
                doc.ActiveWindow.VerticalPercentScrolled = 0;
                doc.SaveAs2(Path.Combine(directory, "startup128.docx"), WordInterop.WdSaveFormat.wdFormatXMLDocument);
                PumpViewer(300);
                Console.WriteLine("Startup fixture generated: Pictures=" + doc.InlineShapes.Count);
                foreach (bool gated in new[] { false, true }) {
                    MeasureStartupIndex(app, doc, gated);
                }
                using (var controller = new WordController(app)) {
                    foreach (string mode in new[] { "close", "build", "cache", "disabled", "error", "retry" }) {
                        CheckStartupSession(controller, doc, mode);
                    }
                }
            }
            finally {
                if (doc != null) {
                    doc.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }
                if (app != null) {
                    app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }
                SynchronizationContext.SetSynchronizationContext(previous);
                Directory.Delete(directory, true);
            }
        }

        private static void MeasureStartupIndex(WordInterop.Application app, WordInterop.Document doc, bool gated) {
            var viewer = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"), TransitionSource()) { AnimationOverride = true };
            var frames = new List<double>();
            var clock = Stopwatch.StartNew();
            bool settled = false;
            EventHandler render = (s, e) => {
                if (!settled) {
                    frames.Add(clock.Elapsed.TotalMilliseconds);
                }
                settled = TransitionField<bool>(viewer, "presentationSettled");
            };
            try {
                viewer.Show();
                viewer.UpdateLayout();
                viewer.SetImage(TransitionBitmap());
                viewer.UpdateLayout();
                CompositionTarget.Rendering += render;
                var task = MeasureStartupWork(app, doc, viewer, gated, clock);
                WaitUntil(() => task.IsCompleted);
                task.GetAwaiter().GetResult();
                WaitUntil(() => TransitionField<bool>(viewer, "presentationSettled"));
                PumpViewer(50);
                double max = 0;
                for (int i = 1; i < frames.Count; i++) {
                    max = Math.Max(max, frames[i] - frames[i - 1]);
                }
                Console.WriteLine("Startup128Frames Gated=" + gated + " Frames=" + frames.Count + " MaxGapMs=" + max.ToString("F1"));
            }
            finally { CompositionTarget.Rendering -= render; viewer.CloseImmediately(); }
        }

        private static async Task MeasureStartupWork(WordInterop.Application app, WordInterop.Document doc, ViewerWindow viewer, bool gated, Stopwatch clock) {
            if (gated) {
                await viewer.WaitForPresentationAsync(CancellationToken.None);
            }
            else {
                await viewer.Dispatcher.InvokeAsync(() => { }, DispatcherPriority.ContextIdle);
            }
            bool settled = TransitionField<bool>(viewer, "presentationSettled");
            Check(settled == gated, "Actual 128-picture index starts before/after presentation: " + gated);
            long started = clock.ElapsedMilliseconds;
            var builder = new PictureIndexBuilder();
            var entries = await builder.Build(app, doc, viewer.Dispatcher, CancellationToken.None);
            try {
                Check(entries.Count == 128, "128-picture timing fixture fully indexed: " + gated);
                Console.WriteLine("Startup128Index Gated=" + gated + " StartedMs=" + started + " MaxExportMs=" + builder.MaxExportMilliseconds);
            }
            finally { foreach (var entry in entries) { entry.Dispose(); } }
        }

        private static void CheckStartupSession(WordController controller, WordInterop.Document doc, string mode) {
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            Guid session = Guid.NewGuid();
            var range = doc.InlineShapes[1].Range;
            SetControllerField(controller, "source", doc.ActiveWindow);
            SetControllerField(controller, "document", doc);
            SetControllerField(controller, "hwnd", new IntPtr(doc.ActiveWindow.Hwnd));
            SetControllerField(controller, "horizontal", doc.ActiveWindow.HorizontalPercentScrolled);
            SetControllerField(controller, "session", session);
            SetControllerField(controller, "pending", true);
            SetControllerField(controller, "initialRange", range.Duplicate);
            SetControllerField(controller, "initialInline", true);
            SetControllerField(controller, "initialBounds", PicturePosition.TryGet(doc.ActiveWindow, range, true, null));
            SetControllerField(controller, "indexBuilder", null);
            var snapshot = PictureSource.Capture(range, true).Read(session, "initial", true);
            typeof(WordController).GetMethod("Open", flags).Invoke(controller,
                new object[] { session, mode == "error" ? null : snapshot, mode == "error" ? "LoadFailed" : null });
            var viewer = ControllerField<ViewerSession>(controller, "viewer");
            SessionDo(viewer, w => w.AnimationOverride = mode != "disabled");
            var presented = viewer.WaitForPresentationAsync(CancellationToken.None);
            bool earlyWork = false;
            int observations = 0;
            DispatcherHookEventHandler observe = (s, e) => {
                if (viewer.IsClosing || presented.IsCompleted) {
                    return;
                }
                observations++;
                earlyWork |= ControllerField<PictureIndexBuilder>(controller, "indexBuilder") != null ||
                    ControllerField<bool>(controller, "indexReady") || ControllerField<IDictionary>(controller, "cache").Count > 1;
            };
            Dispatcher.CurrentDispatcher.Hooks.OperationCompleted += observe;
            try {
                if (mode == "close") {
                    WaitUntil(() => ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                    SessionDo(viewer, w => w.Close());
                    WaitUntil(() => ControllerField<ViewerSession>(controller, "viewer") == null);
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") == null, "Closing during entrance cancels deferred index");
                    return;
                }
                if (mode == "retry") {
                    WaitUntil(() => SessionHasTransition(viewer));
                    typeof(WordController).GetMethod("Retry", flags).Invoke(controller, null);
                }
                WaitUntil(() => ControllerField<bool>(controller, "indexReady"));
                Check(!earlyWork, "Controller performs no index/cache restore/prefetch before presentation: " + mode);
                Check(ControllerField<IList>(controller, "pictures").Count == 128, "Controller indexes 128 pictures: " + mode);
                if (mode == "build") {
                    WaitUntil(() => ControllerField<IDictionary>(controller, "documentIndexes")[doc] is DocumentIndexCache cached && cached.Pending == null);
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") != null, "First session builds index after entrance");
                }
                else {
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") == null, "Subsequent session restores cached index: " + mode);
                }
                if (mode != "error") {
                    WaitUntil(() => ControllerField<IDictionary>(controller, "cache").Count == 2);
                    // Navigation loads a new image immediately, but extracting its uncached
                    // neighbor must wait until that image's fade is finished.
                    SessionDo(viewer, w => w.AnimationOverride = true);
                    typeof(WordController).GetMethod("Navigate", flags).Invoke(controller, new object[] { 1 });
                    WaitUntil(() => SessionHasTransition(viewer));
                    PumpViewer(60);
                    Check(ControllerField<IDictionary>(controller, "cache").Count == 2, "Neighbor prefetch waits through navigation fade: " + mode);
                    WaitUntil(() => ControllerField<IDictionary>(controller, "cache").Count == 3);
                    Check(TransitionField<bool>(viewer, "presentationSettled"), "Neighbor extraction follows navigation presentation: " + mode);
                }
                Console.WriteLine("StartupController Mode=" + mode + " PendingObservations=" + observations);
            }
            finally {
                Dispatcher.CurrentDispatcher.Hooks.OperationCompleted -= observe;
                SessionClose(viewer);
            }
        }
    }
}