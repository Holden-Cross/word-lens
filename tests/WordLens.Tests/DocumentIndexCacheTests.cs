using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using WordLens.Viewer;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void DocumentIndexFingerprintTests() {
            string path = Path.Combine(Path.GetTempPath(), "WordLensFingerprint-" + Guid.NewGuid().ToString("N"));
            try {
                File.WriteAllText(path, "first");
                var timestamp = File.GetLastWriteTimeUtc(path);
                string first = DocumentIndexCache.HashFile(path, CancellationToken.None).GetAwaiter().GetResult();
                File.WriteAllText(path, "other");
                File.SetLastWriteTimeUtc(path, timestamp);
                Check(first != DocumentIndexCache.HashFile(path, CancellationToken.None).GetAwaiter().GetResult(),
                    "Index fingerprint detects equal-length changes with identical timestamps");
                using (var locked = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None)) {
                    Check(DocumentIndexCache.HashFile(path, CancellationToken.None).GetAwaiter().GetResult() == null,
                        "Unreadable index file fails closed without throwing");
                }
                using (var cancellation = new CancellationTokenSource()) {
                    cancellation.Cancel();
                    var task = DocumentIndexCache.HashFile(path, cancellation.Token);
                    try {
                        task.GetAwaiter().GetResult();
                    }
                    catch (OperationCanceledException) { }
                    Check(task.IsCanceled, "Index file hashing respects cancellation");
                }
            }
            finally { File.Delete(path); }
        }

        // Runs the actual controller indexing path without showing or disabling any user window.
        private static Task BeginCachedIndex(WordController controller, WordInterop.Document document, int clicked = 1) {
            PictureIndexEntry entry;
            if (clicked == 0) {
                var shape = document.Shapes[1];
                var range = shape.Anchor.Duplicate;
                range.Expand(WordInterop.WdUnits.wdParagraph);
                entry = PictureIndexEntry.Create(range, false, shape.ID.ToString(CultureInfo.InvariantCulture), int.MaxValue);
            }
            else {
                entry = PictureIndexEntry.Create(document.InlineShapes[clicked].Range.Duplicate, true, null, int.MaxValue);
            }
            var session = Guid.NewGuid();
            SetControllerField(controller, "document", document);
            var preview = TestSession();
            SessionDo(preview, w => w.Hide());
            SetControllerField(controller, "viewer", preview);
            SetControllerField(controller, "session", session);
            SetControllerField(controller, "cancellation", new CancellationTokenSource());
            SetControllerField(controller, "currentPicture", entry);
            SetControllerField(controller, "currentIndex", 0);
            ControllerField<List<PictureIndexEntry>>(controller, "pictures").Add(entry);
            return (Task)typeof(WordController).GetMethod("BuildIndex", BindingFlags.NonPublic | BindingFlags.Instance)
                .Invoke(controller, new object[] { session });
        }
        private static void EndCachedIndex(WordController controller) {
            var window = ControllerField<ViewerSession>(controller, "viewer");
            typeof(WordController).GetMethod("EndSession", BindingFlags.NonPublic | BindingFlags.Instance).Invoke(controller, null);
            SessionClose(window);
        }
        private static void CompleteCachedIndex(Task task) {
            WaitUntil(() => task.IsCompleted);
            task.GetAwaiter().GetResult();
        }
        private static System.Collections.IDictionary IndexCaches(WordController controller) =>
            ControllerField<System.Collections.IDictionary>(controller, "documentIndexes");

        private static void DocumentIndexCacheProbe() {
            string directory = Path.Combine(Path.GetTempPath(), "WordLensCache-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            WordInterop.Application app = null;
            var previous = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            try {
                string imagePath = Path.Combine(directory, "image.png");
                using (var image = new System.Drawing.Bitmap(32, 24)) {
                    image.Save(imagePath);
                }
                app = new WordInterop.Application { Visible = false };
                var document = app.Documents.Add();
                document.InlineShapes.AddPicture(imagePath, false, true, document.Range(0, 0));
                document.Range(document.Content.End - 1, document.Content.End - 1).InsertAfter("\r");
                var table = document.Tables.Add(document.Range(document.Content.End - 1, document.Content.End - 1), 1, 1);
                var second = document.InlineShapes.AddPicture(imagePath, false, true, table.Cell(1, 1).Range);
                second.PictureFormat.CropLeft = second.Width / 4;
                var floating = document.Shapes.AddPicture(imagePath, false, true, Anchor: document.InlineShapes[1].Range);
                document.Shapes.AddPicture(imagePath, false, true, Anchor: document.InlineShapes[1].Range);
                string path = Path.Combine(directory, "saved.docx");
                document.SaveAs2(path, WordInterop.WdSaveFormat.wdFormatXMLDocument);
                using (var controller = new WordController(app)) {
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder").ExportCount > 0 && IndexCaches(controller).Count == 1,
                        "Saved document first preview builds and caches a complete index");
                    var expected = ControllerField<List<PictureIndexEntry>>(controller, "pictures")
                        .Select(e => e.Inline + ":" + e.DrawingId + ":" + e.Position).ToArray();
                    Check(expected.Length == 4, "Cache fixture includes table image and shared floating anchors");
                    var firstCache = ((DocumentIndexCache)IndexCaches(controller)[document]);
                    EndCachedIndex(controller);
                    Check(ControllerField<List<PictureIndexEntry>>(controller, "pictures").Count == 0 &&
                        ControllerField<System.Collections.IDictionary>(controller, "cache").Count == 0 && IndexCaches(controller).Count == 1,
                        "Preview close releases session ranges and bitmaps while retaining scalar index");

                    string contentBeforeHit = IndexContent(document.WordOpenXML);
                    string fileBeforeHit = DocumentIndexCache.HashFile(path, CancellationToken.None).GetAwaiter().GetResult();
                    CompleteCachedIndex(BeginCachedIndex(controller, document, 2));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") == null,
                        "Unchanged second preview performs no index XML exports");
                    var actual = ControllerField<List<PictureIndexEntry>>(controller, "pictures");
                    Check(actual.Select(e => e.Inline + ":" + e.DrawingId + ":" + e.Position).SequenceEqual(expected) &&
                        ControllerField<int>(controller, "currentIndex") == actual.Count - 1,
                        "Restored mixed index preserves order and selects the different clicked table picture");
                    Check(actual.Last().Read(Guid.NewGuid()).Crop.Left > 24000 && actual.All(e => e.Read(Guid.NewGuid()) != null),
                        "Restored table and floating entries remain readable with correct crop");
                    Check(document.Saved && IndexContent(document.WordOpenXML) == contentBeforeHit &&
                        DocumentIndexCache.HashFile(path, CancellationToken.None).GetAwaiter().GetResult() == fileBeforeHit,
                        "Cache hit preserves document content, saved state and disk bytes");
                    EndCachedIndex(controller);
                    CompleteCachedIndex(BeginCachedIndex(controller, document, 0));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") == null &&
                        !ControllerField<List<PictureIndexEntry>>(controller, "pictures")[ControllerField<int>(controller, "currentIndex")].Inline,
                        "Cache hit opens the clicked floating instance at a shared anchor");
                    EndCachedIndex(controller);

                    document.Range(0, 0).InsertBefore("changed");
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") != null && IndexCaches(controller).Count == 0 && !document.Saved,
                        "Unsaved edit invalidates cache and does not publish a replacement");
                    EndCachedIndex(controller);
                    document.Save();
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(IndexCaches(controller).Count == 1 && ((DocumentIndexCache)IndexCaches(controller)[document]).Fingerprint != firstCache.Fingerprint,
                        "Saving edits builds a cache for the new file fingerprint");
                    EndCachedIndex(controller);

                    document.Range(0, 0).InsertBefore("saved before next preview");
                    document.Save();
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") != null, "Edit then save cannot reuse old saved index");
                    EndCachedIndex(controller);
                    document.SaveAs2(Path.Combine(directory, "renamed.docx"), WordInterop.WdSaveFormat.wdFormatXMLDocument);
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") != null &&
                        ((DocumentIndexCache)IndexCaches(controller)[document]).Path.EndsWith("renamed.docx"), "Save As invalidates old path");
                    EndCachedIndex(controller);

                    ((DocumentIndexCache)IndexCaches(controller)[document]).Items = Array.Empty<DocumentIndexCache.Item>();
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") != null && ((DocumentIndexCache)IndexCaches(controller)[document]).Items.Length == 4,
                        "Missing clicked item falls back to full build");
                    EndCachedIndex(controller);
                    ((DocumentIndexCache)IndexCaches(controller)[document]).Items.Last().End = int.MaxValue;
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") != null &&
                        ControllerField<List<PictureIndexEntry>>(controller, "pictures").Count == 4,
                        "Partial restore failure releases ranges and rebuilds without duplicates");
                    EndCachedIndex(controller);

                    string savedPath = document.FullName;
                    Check(DocumentIndexCache.HashFile(Path.Combine(directory, "missing.docx"), CancellationToken.None).GetAwaiter().GetResult() == null,
                        "Unavailable file returns no fingerprint");
                    IndexCaches(controller).Clear();
                    var canceled = BeginCachedIndex(controller, document);
                    EndCachedIndex(controller);
                    WaitUntil(() => canceled.IsCompleted);
                    Check(!canceled.IsFaulted && IndexCaches(controller).Count == 0 &&
                        ControllerField<List<PictureIndexEntry>>(controller, "pictures").Count == 0,
                        "Close during hash cancels without late index or cache writes");

                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    EndCachedIndex(controller);
                    document.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                    PumpViewer(200);
                    Check(IndexCaches(controller).Count == 0, "Document close removes cached document instance");
                    document = app.Documents.Open(savedPath, ReadOnly: true);
                    CompleteCachedIndex(BeginCachedIndex(controller, document));
                    Check(ControllerField<PictureIndexBuilder>(controller, "indexBuilder") != null, "Reopened document starts with a fresh index");
                    EndCachedIndex(controller);

                    var unsaved = app.Documents.Add();
                    unsaved.InlineShapes.AddPicture(imagePath, false, true, unsaved.Range(0, 0));
                    unsaved.SaveAs2(Path.Combine(directory, "other.docx"), WordInterop.WdSaveFormat.wdFormatXMLDocument);
                    CompleteCachedIndex(BeginCachedIndex(controller, unsaved));
                    EndCachedIndex(controller);
                    Check(IndexCaches(controller).Count == 2, "Separate open documents retain independent caches");
                    // Close after Save As without another preview: cleanup must use the live path.
                    unsaved.SaveAs2(Path.Combine(directory, "other-renamed.docx"), WordInterop.WdSaveFormat.wdFormatXMLDocument);
                    unsaved.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                    PumpViewer(100);
                    Check(IndexCaches(controller).Count == 1 && IndexCaches(controller).Contains(document),
                        "Close after Save As removes only the matching document cache");
                    unsaved = app.Documents.Add();
                    unsaved.InlineShapes.AddPicture(imagePath, false, true, unsaved.Range(0, 0));
                    CompleteCachedIndex(BeginCachedIndex(controller, unsaved));
                    Check(!IndexCaches(controller).Contains(unsaved), "New unsaved document is never cached");
                    EndCachedIndex(controller);
                    var canceledBuild = BeginCachedIndex(controller, unsaved);
                    EndCachedIndex(controller);
                    WaitUntil(() => canceledBuild.IsCompleted);
                    Check(!IndexCaches(controller).Contains(unsaved) && ControllerField<List<PictureIndexEntry>>(controller, "pictures").Count == 0,
                        "Close during index build never publishes a partial cache");
                    unsaved.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                    controller.Dispose();
                    Check(IndexCaches(controller).Count == 0, "Controller disposal clears all document caches");
                }
            }
            finally {
                app?.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                SynchronizationContext.SetSynchronizationContext(previous);
                // Office can keep its package handle briefly after Quit returns.
                for (int attempt = 0; attempt < 20; attempt++) {
                    try {
                        Directory.Delete(directory, true);
                        break;
                    }
                    catch (IOException) when (attempt < 19) { Thread.Sleep(100); }
                }
            }
        }
    }
}