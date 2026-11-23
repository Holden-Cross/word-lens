using System;
using System.Diagnostics;
using System.Linq;
using System.Threading;
using System.Windows.Threading;
using System.Xml.Linq;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void WordIndexProbe(bool includeWindow = true) {
            string directory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "WordLensIndex-" + Guid.NewGuid().ToString("N"));
            System.IO.Directory.CreateDirectory(directory);
            WordInterop.Application app = null;
            try {
                string path = System.IO.Path.Combine(directory, "fixture.png");
                using (var bitmap = new System.Drawing.Bitmap(320, 240, System.Drawing.Imaging.PixelFormat.Format32bppArgb)) {
                    var data = bitmap.LockBits(new System.Drawing.Rectangle(0, 0, 320, 240), System.Drawing.Imaging.ImageLockMode.WriteOnly,
                        System.Drawing.Imaging.PixelFormat.Format32bppArgb);
                    try {
                        var pixels = new byte[320 * 240 * 4];
                        new Random(42).NextBytes(pixels);
                        for (int i = 3; i < pixels.Length; i += 4) {
                            pixels[i] = 255;
                        }

                        System.Runtime.InteropServices.Marshal.Copy(pixels, 0, data.Scan0, pixels.Length);
                    }
                    finally { bitmap.UnlockBits(data); }
                    bitmap.Save(path, System.Drawing.Imaging.ImageFormat.Png);
                }
                app = new WordInterop.Application { Visible = false };
                IndexingProbe(app, path, includeWindow);
            }
            finally {
                if (app != null) {
                    app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }

                System.IO.Directory.Delete(directory, true);
            }
        }

        private static void IndexingProbe(WordInterop.Application app, string path, bool includeWindow = true) {
            var previousContext = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            try {
                MixedBlockProbe(app, path);
                foreach (bool separateParagraphs in new[] { false, true }) {
                    var document = app.Documents.Add();
                    try {
                        const int count = 65;
                        for (int i = 0; i < count; i++) {
                            if (separateParagraphs && i > 0) {
                                document.Range(document.Content.End - 1, document.Content.End - 1).InsertAfter("\r");
                            }

                            var image = document.InlineShapes.AddPicture(path, false, true, document.Range(document.Content.End - 1, document.Content.End - 1));
                            if (i % 2 == 1) {
                                image.PictureFormat.CropLeft = image.Width / 4;
                            }
                        }
                        var floating = document.Shapes.AddPicture(path, false, true, Anchor: document.InlineShapes[1].Range);
                        // Settle Word's initial view settings before the content/save-state baseline.
                        document.ActiveWindow.View.Type = WordInterop.WdViewType.wdPrintView;
                        document.ActiveWindow.View.Zoom.Percentage = 100;
                        PumpViewer(100);
                        string before = null;
                        bool saved = document.Saved;
                        var cursor = app.System.Cursor;
                        var baseline = Stopwatch.StartNew();
                        var expected = new System.Collections.Generic.List<PictureIndexEntry>();
                        try {
                            for (int i = 1; i <= count; i++) {
                                expected.Add(PictureIndexEntry.Create(document.InlineShapes[i].Range.Duplicate, true, null, i));
                            }

                            var anchor = floating.Anchor.Duplicate;
                            anchor.Expand(WordInterop.WdUnits.wdParagraph);
                            expected.Add(PictureIndexEntry.Create(anchor, false, floating.ID.ToString(), count + 1));
                            baseline.Stop();
                            // Word's first range serialization updates its exported view settings.
                            // Establish the content baseline after the old implementation has run.
                            // Large synthetic fixtures also acquire lastRenderedPageBreak markers
                            // during lazy pagination. Finish layout before taking the baseline.
                            document.Repaginate();
                            before = IndexContent(document.WordOpenXML);
                            var builder = new PictureIndexBuilder();
                            var task = builder.Build(app, document, Dispatcher.CurrentDispatcher, CancellationToken.None);
                            WaitUntil(() => task.IsCompleted);
                            var actual = task.GetAwaiter().GetResult();
                            try {
                                Check(actual.Count == expected.Count && actual.OrderBy(e => e.Order).Zip(expected, (a, b) =>
                                    a.Inline == b.Inline && a.DrawingId == b.DrawingId && a.Position == b.Position).All(equal => equal),
                                    "Chunk index matches per-picture baseline: separate=" + separateParagraphs);
                                Check(builder.CandidateCount == count + 1 && builder.ExportCount <= 6 && builder.FallbackCount <= 1,
                                    "Three inline blocks plus bounded single-object fallback and uncovered anchor");
                                var enumerationOrder = actual.OrderBy(e => e.Order).ToArray();
                                foreach (int i in new[] { 0, 31, 32, 63, 64 }) {
                                    Check(enumerationOrder[i].Read(Guid.NewGuid()).Crop.Left == expected[i].Read(Guid.NewGuid()).Crop.Left,
                                        "Grouped index preserves crop instance " + i);
                                }

                                Check(app.System.Cursor == cursor, "Index restores Word cursor");
                                Console.WriteLine("IndexBenchmark Separate=" + separateParagraphs + " Candidates=" + builder.CandidateCount +
                                    " BaselineMs=" + baseline.ElapsedMilliseconds + " BaselineExports=" + (count + 1) +
                                    " GroupedMs=" + builder.ElapsedMilliseconds + " BlockExports=" + builder.ExportCount + " MaxUiBatchMs=" + builder.MaxBatchMilliseconds);
                            }
                            finally {
                                foreach (var entry in actual) {
                                    entry.Dispose();
                                }
                            }
                        }
                        finally {
                            foreach (var entry in expected) {
                                entry.Dispose();
                            }
                        }

                        // Cancel after the first await, while local ranges are owned by the builder.
                        using (var cancellation = new CancellationTokenSource()) {
                            var builder = new PictureIndexBuilder();
                            var task = builder.Build(app, document, Dispatcher.CurrentDispatcher, cancellation.Token);
                            cancellation.Cancel();
                            WaitUntil(() => task.IsCompleted);
                            bool canceled = false;
                            try {
                                task.GetAwaiter().GetResult();
                            }
                            catch (OperationCanceledException) { canceled = true; }
                            Check(canceled && app.System.Cursor == cursor, "Index cancellation restores cursor and publishes no entries");
                        }
                        using (var cancellation = new CancellationTokenSource()) {
                            var builder = new PictureIndexBuilder();
                            var task = builder.Build(app, document, Dispatcher.CurrentDispatcher, cancellation.Token,
                                () => { if (builder.ExportCount > 0) { cancellation.Cancel(); } });
                            WaitUntil(() => task.IsCompleted);
                            bool canceled = false;
                            try {
                                task.GetAwaiter().GetResult();
                            }
                            catch (OperationCanceledException) { canceled = true; }
                            Check(canceled && builder.ExportCount == 1, "Cancel after XML export discards block and publishes no entries");
                        }
                        using (var cancellation = new CancellationTokenSource()) {
                            var published = new System.Collections.Generic.List<PictureIndexEntry>();
                            try {
                                var builder = new PictureIndexBuilder();
                                var task = builder.Build(app, document, Dispatcher.CurrentDispatcher, cancellation.Token,
                                    publish: entries => { published.AddRange(entries); cancellation.Cancel(); });
                                WaitUntil(() => task.IsCompleted);
                                bool canceled = false;
                                try {
                                    task.GetAwaiter().GetResult();
                                }
                                catch (OperationCanceledException) { canceled = true; }
                                Check(canceled && published.Count > 0 && published.All(e => e.Range != null),
                                    "Cancel after publication preserves recipient-owned entries");
                                published[0].Read(Guid.NewGuid());
                                Check(app.System.Cursor == cursor, "Incremental cancellation restores cursor");
                            }
                            finally { foreach (var entry in published) { entry.Dispose(); } }
                        }
                        string after = IndexContent(document.WordOpenXML);
                        if (after != before || document.Saved != saved) {
                            System.IO.File.WriteAllText(System.IO.Path.Combine(System.IO.Path.GetTempPath(), "index-before.xml"), before);
                            System.IO.File.WriteAllText(System.IO.Path.Combine(System.IO.Path.GetTempPath(), "index-after.xml"), after);
                            Console.WriteLine("SaveStateBefore=" + saved + " SaveStateAfter=" + document.Saved + " ContentEqual=" + (before == after));
                        }
                        Check(after == before && document.Saved == saved,
                            "Batch index and cancellation preserve document and save state");
                        if (includeWindow) {
                            ProgressiveNavigationProbe(app, document);
                            CloseDuringIndexProbe(app, document);
                        }
                    }
                    finally { document.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges); }
                }
            }
            finally { SynchronizationContext.SetSynchronizationContext(previousContext); }
        }

        private static string IndexContent(string xml) {
            var package = System.Xml.Linq.XDocument.Parse(FixtureContent(xml));
            System.Xml.Linq.XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            // Range serialization changes Word's cached pagination markers even after
            // Repaginate (observed 21 -> 1). They are not authored page breaks (w:br).
            // Retain all actual text, explicit breaks, drawings, crop and media bytes.
            foreach (var marker in package.Descendants(w + "lastRenderedPageBreak").ToArray()) {
                marker.Remove();
            }

            return package.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
        }

        private static string FixtureContent(string xml) {
            // WordOpenXML can regenerate revision and empty-paragraph IDs even on
            // repeated read-only serialization. Compare every other XML node and byte.
            var package = XDocument.Parse(DocumentContent(xml));
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            XNamespace w14 = "http://schemas.microsoft.com/office/word/2010/wordml";
            foreach (var attribute in package.Descendants().Attributes().Where(a => a.Name.Namespace == w && a.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal)).ToArray()) {
                attribute.Remove();
            }

            foreach (var attribute in package.Descendants().Attributes(w14 + "paraId").ToArray()) {
                attribute.Remove();
            }

            foreach (var ids in package.Descendants(w + "rsids").ToArray()) {
                ids.Remove();
            }

            return package.ToString(SaveOptions.DisableFormatting);
        }

        private static void MixedBlockProbe(WordInterop.Application app, string path) {
            var document = app.Documents.Add();
            var expected = new System.Collections.Generic.List<PictureIndexEntry>();
            try {
                document.Content.Text = "line\rpicture\rtable\r";
                document.InlineShapes.AddHorizontalLineStandard(document.Paragraphs[1].Range);
                var picture = document.InlineShapes.AddPicture(path, false, true, document.Paragraphs[2].Range);
                var table = document.Tables.Add(document.Range(document.Content.End - 1, document.Content.End - 1), 1, 1);
                var cell = table.Cell(1, 1).Range;
                cell.Collapse(WordInterop.WdCollapseDirection.wdCollapseStart);
                document.InlineShapes.AddPicture(path, false, true, cell);
                document.Shapes.AddPicture(path, false, true, Anchor: picture.Range);
                document.Shapes.AddPicture(path, false, true, Anchor: picture.Range);
                int count = document.InlineShapes.Count;
                for (int n = 1; n <= count; n++) {
                    var shape = document.InlineShapes[n];
                    if (shape.Type != WordInterop.WdInlineShapeType.wdInlineShapePicture) {
                        continue;
                    }

                    expected.Add(PictureIndexEntry.Create(shape.Range.Duplicate, true, null, n));
                }
                for (int n = 1; n <= document.Shapes.Count; n++) {
                    var shape = document.Shapes[n];
                    var range = shape.Anchor.Duplicate;
                    range.Expand(WordInterop.WdUnits.wdParagraph);
                    expected.Add(PictureIndexEntry.Create(range, false, shape.ID.ToString(), count + n));
                }
                var builder = new PictureIndexBuilder();
                var task = builder.Build(app, document, Dispatcher.CurrentDispatcher, CancellationToken.None);
                WaitUntil(() => task.IsCompleted);
                var actual = task.GetAwaiter().GetResult();
                try {
                    Check(actual.Count == 4 && actual.OrderBy(e => e.Order).Zip(expected, (a, b) =>
                        a.DrawingId == b.DrawingId && a.Position == b.Position && a.Inline == b.Inline).All(equal => equal),
                        "Table pictures and two shared floating anchors match original extraction");
                    Check(builder.FallbackCount > 0, "Non-drawing inline object triggers strict local fallback");
                }
                finally {
                    foreach (var entry in actual) {
                        entry.Dispose();
                    }
                }
            }
            finally { foreach (var entry in expected) { entry.Dispose(); } document.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges); }
        }

        private static void ProgressiveNavigationProbe(WordInterop.Application app, WordInterop.Document document) {
            using (var controller = new WordController(app)) {
                var session = Guid.NewGuid();
                var initial = document.InlineShapes[document.InlineShapes.Count].Range.Duplicate;
                var seed = PictureIndexEntry.Create(initial, true, null, int.MaxValue);
                var viewer = TestSession(controller);
                var pictures = ControllerField<System.Collections.Generic.List<PictureIndexEntry>>(controller, "pictures");
                SetControllerField(controller, "session", session);
                SetControllerField(controller, "viewer", viewer);
                SetControllerField(controller, "document", document);
                SetControllerField(controller, "cancellation", new CancellationTokenSource());
                SetControllerField(controller, "currentPicture", seed);
                SetControllerField(controller, "currentIndex", 0);
                pictures.Add(seed);
                viewer.SetIndex(0, 1, false);
                try {
                    var load = (System.Threading.Tasks.Task)typeof(WordController).GetMethod("Load", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)
                        .Invoke(controller, new object[] { seed.Read(session), null });
                    WaitUntil(() => load.IsCompleted);
                    load.GetAwaiter().GetResult();
                    var originalSnapshot = ControllerField<WordLens.Core.ImageSnapshot>(controller, "currentSnapshot");
                    SessionDo(viewer, w => w.State.Rotate(1));
                    int batches = 0;
                    PictureIndexEntry navigated = null;
                    var builder = new PictureIndexBuilder();
                    var task = builder.Build(app, document, Dispatcher.CurrentDispatcher, CancellationToken.None, publish: entries => {
                        var selected = ControllerField<PictureIndexEntry>(controller, "currentPicture");
                        var snapshot = ControllerField<WordLens.Core.ImageSnapshot>(controller, "currentSnapshot");
                        double scale = SessionRead(viewer, w => w.State.Scale);
                        int rotation = SessionRead(viewer, w => w.State.Rotation);
                        typeof(WordController).GetMethod("MergeIndex", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)
                            .Invoke(controller, new object[] { session, viewer, entries });
                        Check(ReferenceEquals(selected, ControllerField<PictureIndexEntry>(controller, "currentPicture")) &&
                            ReferenceEquals(snapshot, ControllerField<WordLens.Core.ImageSnapshot>(controller, "currentSnapshot")) &&
                            SessionRead(viewer, w => w.State.Rotation == rotation && w.State.Scale == scale),
                            "Incremental merge preserves selected instance, snapshot and transforms");
                        Check(!ControllerField<bool>(controller, "indexReady"), "Navigation is tested before index completion");
                        if (batches++ == 0) {
                            Check(ReferenceEquals(originalSnapshot, snapshot) && pictures.Count > 1 && pictures.Count < document.InlineShapes.Count + document.Shapes.Count,
                                "First batch is published before full index and preserves first image");
                            Check(SessionRead(viewer, w => FindVisual<System.Windows.Controls.Button>(w, "PreviousButton").IsEnabled), "Known previous image is enabled during indexing");
                            foreach (string name in new[] { "PreviousButton", "NextButton", "PreviousButton" }) {
                                SessionDo(viewer, w => FindVisual<System.Windows.Controls.Button>(w, name).RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent)));
                                PumpViewer(20);
                            }
                            navigated = ControllerField<PictureIndexEntry>(controller, "currentPicture");
                            Check(!ReferenceEquals(navigated, seed), "Pending index accepts navigation");
                        }
                    });
                    WaitUntil(() => task.IsCompleted);
                    Check(task.GetAwaiter().GetResult().Count == 0 && batches > 1, "Published entries are transferred in multiple batches without returning duplicates");
                    WaitUntil(() => ControllerField<WordLens.Core.ImageSnapshot>(controller, "currentSnapshot") != null);
                    Check(ControllerField<WordLens.Core.ImageSnapshot>(controller, "currentSnapshot").Crop.Left == navigated.Read(session).Crop.Left,
                        "Rapid incremental navigation renders final target crop");
                    var stale = PictureIndexEntry.Create(document.InlineShapes[1].Range.Duplicate, true, null, 1);
                    typeof(WordController).GetMethod("MergeIndex", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)
                        .Invoke(controller, new object[] { Guid.NewGuid(), viewer, new[] { stale } });
                    Check(stale.Range == null, "Stale session batch is disposed instead of merged");
                    Check(pictures.Count == document.InlineShapes.Count + document.Shapes.Count &&
                        System.Linq.Enumerable.Count(pictures, p => ReferenceEquals(p, seed)) == 1 &&
                        ReferenceEquals(navigated, ControllerField<PictureIndexEntry>(controller, "currentPicture")),
                        "Full incremental index deduplicates seed and retains navigation target");
                    var finish = (System.Threading.Tasks.Task)typeof(WordController).GetMethod("BuildIndex", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)
                        .Invoke(controller, new object[] { session });
                    WaitUntil(() => finish.IsCompleted);
                    finish.GetAwaiter().GetResult();
                    Check(ControllerField<bool>(controller, "indexReady") && ReferenceEquals(navigated, ControllerField<PictureIndexEntry>(controller, "currentPicture")),
                        "Index completion retains current instance instead of returning to initial image");
                    Check(ControllerField<System.Collections.IDictionary>(controller, "cache").Count <= 3, "Incremental sorting keeps cache bounded");
                }
                finally { SessionClose(viewer); }
            }
        }

        private static void CloseDuringIndexProbe(WordInterop.Application app, WordInterop.Document document) {
            using (var controller = new WordController(app)) {
                var initial = document.InlineShapes[1].Range.Duplicate;
                var session = Guid.NewGuid();
                SetControllerField(controller, "source", document.ActiveWindow);
                SetControllerField(controller, "document", document);
                SetControllerField(controller, "hwnd", new IntPtr(document.ActiveWindow.Hwnd));
                SetControllerField(controller, "session", session);
                SetControllerField(controller, "pending", true);
                SetControllerField(controller, "initialRange", initial);
                SetControllerField(controller, "initialInline", true);
                var snapshot = PictureSource.Capture(initial, true).Read(session, "initial", true);
                typeof(WordController).GetMethod("Open", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)
                    .Invoke(controller, new object[] { session, snapshot, null });
                WaitUntil(() => ControllerField<PictureIndexBuilder>(controller, "indexBuilder")?.ExportCount > 0);
                SessionDo(ControllerField<WordLens.Viewer.ViewerSession>(controller, "viewer"), w => w.Close());
                PumpViewer(500);
                Check(ControllerField<WordLens.Viewer.ViewerSession>(controller, "viewer") == null &&
                    ControllerField<System.Collections.IList>(controller, "pictures").Count == 0 &&
                    ControllerField<System.Collections.IDictionary>(controller, "cache").Count == 0,
                    "Close during indexing rejects late results and clears session caches");
            }
        }
    }
}