using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static string[] ResumeIdentities(IEnumerable<PictureIndexEntry> entries) => entries
            .OrderBy(e => e.Position).ThenBy(e => e.Order)
            .Select(e => e.Inline + ":" + e.DrawingId + ":" + e.Position + ":" + e.Order).ToArray();

        private static void ObserveCanceledIndex(Task task) {
            WaitUntil(() => task.IsCompleted);
            try {
                task.GetAwaiter().GetResult();
            }
            catch (OperationCanceledException) { }
            Check(!task.IsFaulted, "Interrupted index finishes without a fault");
        }

        // Stop at a dispatcher boundary, without the shared 20ms pump advancing extra blocks.
        private static void WaitForCheckpoint(Func<bool> condition) {
            var frame = new DispatcherFrame();
            var timeout = new DispatcherTimer { Interval = TimeSpan.FromSeconds(15) };
            DispatcherHookEventHandler observe = (s, e) => { if (condition()) { frame.Continue = false; } };
            EventHandler expired = (s, e) => { frame.Continue = false; };
            Dispatcher.CurrentDispatcher.Hooks.OperationCompleted += observe;
            timeout.Tick += expired;
            try {
                timeout.Start();
                if (!condition()) {
                    Dispatcher.PushFrame(frame);
                }
                Check(condition(), "Index reaches requested checkpoint within deadline");
            }
            finally {
                timeout.Stop();
                timeout.Tick -= expired;
                Dispatcher.CurrentDispatcher.Hooks.OperationCompleted -= observe;
            }
        }

        private static void InFlightIndexResume(WordInterop.Application app, WordInterop.Document document, string[] expected, int freshExports, int completedBlocks = 1) {
            var builder = new PictureIndexBuilder();
            PictureIndexBuilder.Progress saved = null;
            using (var cancellation = new CancellationTokenSource()) {
                var task = builder.Build(app, document, Dispatcher.CurrentDispatcher, cancellation.Token,
                    () => { if (builder.ExportCount == completedBlocks + 1) { cancellation.Cancel(); } },
                    entries => { foreach (var entry in entries) { entry.Dispose(); } },
                    checkpoint: state => saved = state);
                while (!task.IsCompleted) {
                    PumpViewer(10);
                }
                try {
                    task.GetAwaiter().GetResult();
                }
                catch (OperationCanceledException) { }
                Check(!task.IsFaulted, "In-flight cancellation completes without a fault");
            }
            Check(saved != null && saved.NextInline == completedBlocks * 32 + 1 &&
                saved.Items.Count == completedBlocks * 32 && builder.ExportCount == completedBlocks + 1,
                "Canceling during the next XML export retains only the last complete block");
            var clock = System.Diagnostics.Stopwatch.StartNew();
            var cached = new DocumentIndexCache { Items = saved.Items.ToArray(), Pending = saved };
            var restored = cached.Restore(document, null, CancellationToken.None);
            var resumedBuilder = new PictureIndexBuilder();
            var resumedTask = resumedBuilder.Build(app, document, Dispatcher.CurrentDispatcher, CancellationToken.None, resume: saved);
            while (!resumedTask.IsCompleted) {
                PumpViewer(10);
            }
            var remaining = resumedTask.GetAwaiter().GetResult();
            try {
                Check(resumedBuilder.ExportCount == freshExports - completedBlocks,
                    "Resume reexports the interrupted block and skips the completed block");
                Check(ResumeIdentities(restored.Concat(remaining)).SequenceEqual(expected),
                    "Resume after in-flight cancellation preserves all image identities");
                Console.WriteLine("InFlightResume CompletedBlocks=" + completedBlocks + " Exports=" + resumedBuilder.ExportCount +
                    " RestoreAndBuildMs=" + clock.ElapsedMilliseconds);
            }
            finally {
                foreach (var entry in restored.Concat(remaining)) {
                    entry.Dispose();
                }
            }
        }

        private static void DocumentIndexResumeProbe() {
            string directory = Path.Combine(Path.GetTempPath(), "WordLensResume-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            WordInterop.Application app = null;
            WordInterop.Document document = null;
            var previous = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            try {
                string imagePath = Path.Combine(directory, "image.png");
                using (var image = new System.Drawing.Bitmap(32, 24)) {
                    image.Save(imagePath);
                }
                app = new WordInterop.Application { Visible = false };
                document = app.Documents.Add();
                for (int i = 0; i < 96; i++) {
                    document.Range(document.Content.End - 1, document.Content.End - 1).InsertBefore("\r");
                    var picture = document.InlineShapes.AddPicture(imagePath, false, true,
                        document.Range(document.Content.End - 1, document.Content.End - 1));
                    if (i == 70) {
                        picture.PictureFormat.CropLeft = picture.Width / 4;
                    }
                }
                for (int i = 0; i < 2; i++) {
                    document.Shapes.AddPicture(imagePath, false, true, Anchor: document.InlineShapes[1].Range);
                }
                for (int i = 0; i < 66; i++) {
                    document.Range(document.Content.End - 1, document.Content.End - 1).InsertBefore("\r");
                    document.Shapes.AddPicture(imagePath, false, true,
                        Anchor: document.Range(document.Content.End - 1, document.Content.End - 1));
                }
                string path = Path.Combine(directory, "resume.docx");
                document.SaveAs2(path, WordInterop.WdSaveFormat.wdFormatXMLDocument);
                string fingerprint = DocumentIndexCache.HashFile(path, CancellationToken.None).GetAwaiter().GetResult();
                var baseline = new PictureIndexBuilder();
                var baselineClock = System.Diagnostics.Stopwatch.StartNew();
                var baselineTask = baseline.Build(app, document, Dispatcher.CurrentDispatcher, CancellationToken.None);
                WaitUntil(() => baselineTask.IsCompleted);
                var expectedEntries = baselineTask.GetAwaiter().GetResult();
                string[] expected = ResumeIdentities(expectedEntries);
                foreach (var entry in expectedEntries) {
                    entry.Dispose();
                }
                Console.WriteLine("ResumeFreshMs=" + baselineClock.ElapsedMilliseconds);
                Check(expected.Length == 164, "Resume fixture contains inline and shared/separate floating anchors");
                InFlightIndexResume(app, document, expected, baseline.ExportCount);

                using (var controller = new WordController(app)) {
                    DocumentIndexCache Partial() => IndexCaches(controller)[document] as DocumentIndexCache;
                    var task = BeginCachedIndex(controller, document);
                    WaitForCheckpoint(() => Partial()?.Pending?.NextInline >= 33);
                    var first = Partial();
                    Check(first.Pending.NextInline == 33 && first.Items.Length == 32,
                        "First checkpoint commits exactly one complete inline block");
                    int exports = ControllerField<PictureIndexBuilder>(controller, "indexBuilder").ExportCount;
                    EndCachedIndex(controller);
                    // Reopen before waiting for the old worker, exercising stale-session cancellation.
                    var resumed = BeginCachedIndex(controller, document, 71);
                    ObserveCanceledIndex(task);
                    WaitForCheckpoint(() => Partial()?.Pending?.NextInline >= 65);
                    Check(first.Items.Length == 32 && first.Pending.NextInline == 33,
                        "Resuming does not mutate the previous checkpoint snapshot");
                    Check(!ControllerField<bool>(controller, "indexReady") &&
                        ControllerField<List<PictureIndexEntry>>(controller, "pictures").Any(e => e.Order == 1) &&
                        ControllerField<PictureIndexEntry>(controller, "currentPicture").Range.Start == document.InlineShapes[71].Range.Start,
                        "Partial restore exposes existing entries and preserves a clicked, previously unindexed picture");
                    exports += ControllerField<PictureIndexBuilder>(controller, "indexBuilder").ExportCount;
                    EndCachedIndex(controller);
                    ObserveCanceledIndex(resumed);

                    task = BeginCachedIndex(controller, document, 0);
                    WaitForCheckpoint(() => Partial()?.Pending?.CompletedFloating.Count >= 34);
                    var floatingCheckpoint = Partial();
                    Check(floatingCheckpoint.Pending.NextInline == 97 && floatingCheckpoint.Pending.CompletedFloating.Count < 68,
                        "Floating checkpoint retains inline metadata and a completed floating block");
                    exports += ControllerField<PictureIndexBuilder>(controller, "indexBuilder").ExportCount;
                    EndCachedIndex(controller);
                    ObserveCanceledIndex(task);
                    var resumeClock = System.Diagnostics.Stopwatch.StartNew();
                    CompleteCachedIndex(BeginCachedIndex(controller, document, 71));
                    var builder = ControllerField<PictureIndexBuilder>(controller, "indexBuilder");
                    Check(builder.ExportCount < baseline.ExportCount && builder.CandidateCount <= 34,
                        "Final resume skips completed inline blocks and floating instances");
                    Check(ResumeIdentities(ControllerField<List<PictureIndexEntry>>(controller, "pictures")).SequenceEqual(expected),
                        "Repeated interrupted resumes equal the fresh index without duplicates or omissions");
                    Check(ControllerField<PictureIndexEntry>(controller, "currentPicture").Read(Guid.NewGuid()).Crop.Left > 24000,
                        "Clicked image retains its crop after partial restoration and merge");
                    Check(Partial().Pending == null && ControllerField<bool>(controller, "indexReady"),
                        "Finished resume becomes a complete cache");
                    Console.WriteLine("ResumeExports Fresh=" + baseline.ExportCount + " Final=" + builder.ExportCount +
                        " Interrupted=" + exports + " FinalMs=" + resumeClock.ElapsedMilliseconds);
                    EndCachedIndex(controller);
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") == null,
                        "Completed resume uses the zero-export cache path on next preview");
                    EndCachedIndex(controller);
                    Check(document.Saved && DocumentIndexCache.HashFile(path, CancellationToken.None).GetAwaiter().GetResult() == fingerprint,
                        "Interrupted indexing and resumes preserve saved state and disk bytes");

                    // Corrupt a partial range: restore must dispose partial results and rebuild.
                    IndexCaches(controller)[document] = floatingCheckpoint;
                    floatingCheckpoint.Items.Last().End = int.MaxValue;
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder").ExportCount == baseline.ExportCount &&
                        ResumeIdentities(ControllerField<List<PictureIndexEntry>>(controller, "pictures")).SequenceEqual(expected),
                        "Invalid partial range falls back to a clean full build");
                    EndCachedIndex(controller);

                    IndexCaches(controller)[document] = first;
                    document.Range(0, 0).InsertBefore("edited");
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(!IndexCaches(controller).Contains(document), "Unsaved edit invalidates partial progress");
                    EndCachedIndex(controller);
                    document.Save();
                    IndexCaches(controller)[document] = first;
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder").ExportCount == baseline.ExportCount &&
                        Partial().Fingerprint != fingerprint, "Saved edits reject partial progress from the old fingerprint");
                    EndCachedIndex(controller);
                    document.SaveAs2(Path.Combine(directory, "renamed.docx"), WordInterop.WdSaveFormat.wdFormatXMLDocument);
                    IndexCaches(controller)[document] = first;
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder").ExportCount == baseline.ExportCount,
                        "Save As rejects partial progress from the old path");
                    EndCachedIndex(controller);

                    IndexCaches(controller).Clear();
                    task = BeginCachedIndex(controller, document);
                    WaitForCheckpoint(() => Partial()?.Pending != null);
                    EndCachedIndex(controller);
                    ObserveCanceledIndex(task);
                    document.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                    document = null;
                    Check(IndexCaches(controller).Count == 0, "Document close clears partial checkpoints");
                }
            }
            finally {
                if (document != null) {
                    document.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }
                if (app != null) {
                    app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }
                SynchronizationContext.SetSynchronizationContext(previous);
                Directory.Delete(directory, true);
            }
        }
    }
}