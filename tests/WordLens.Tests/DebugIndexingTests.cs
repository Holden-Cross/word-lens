using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Threading;
using System.Windows.Threading;
using System.Xml.Linq;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void DebugVstoFixture(string source) {
            string copy = Path.Combine(Path.GetTempPath(), "WordLens-VSTO-index-" + Guid.NewGuid().ToString("N") + ".docx");
            File.Copy(source, copy);
            WordInterop.Application app = null;
            try {
                app = new WordInterop.Application { Visible = true };
                // A COM-created private Word can start with add-ins disconnected.
                // Load the registered VSTO host; do not create an external controller.
                var addIn = app.COMAddIns.Item("WordLens.AddIn");
                if (!addIn.Connect) {
                    addIn.Connect = true;
                }
                var document = app.Documents.Open(copy, ReadOnly: true, AddToRecentFiles: false);
                var range = document.InlineShapes[1].Range;
                range.Select();
                document.ActiveWindow.ScrollIntoView(range, true);
                ViewportWindowProcess(new IntPtr(document.ActiveWindow.Hwnd), out uint wordPid);
                Console.WriteLine("Independent read-only VSTO fixture ready; Word PID=" + wordPid + " AddIn connected=" + addIn.Connect + "; close its Word window to finish.");
                bool ended = false;
                ((WordInterop.ApplicationEvents4_Event)app).Quit += () => ended = true;
                while (!ended) {
                    PumpViewer(100);
                }
            }
            finally {
                if (app != null) {
                    try {
                        app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                    }
                    catch (System.Runtime.InteropServices.COMException) { }
                }
                File.Delete(copy);
            }
        }
        // Opt-in large local fixture. Never open or save the user's original in Word.
        private static void DebugIndexingProbe(string source, bool verifyCrops = false, bool verifyResume = false) {
            string copy = Path.Combine(Path.GetTempPath(), "WordLensIndex-" + Guid.NewGuid().ToString("N") + ".docx");
            byte[] before;
            using (var hash = SHA256.Create())
            using (var stream = File.OpenRead(source)) {
                before = hash.ComputeHash(stream);
            }

            File.Copy(source, copy);
            string[] expected;
            string[] expectedCrops;
            XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            using (var package = System.IO.Packaging.Package.Open(copy, FileMode.Open, FileAccess.Read))
            using (var stream = package.GetPart(new Uri("/word/document.xml", UriKind.Relative)).GetStream()) {
                var drawings = XDocument.Load(stream).Descendants(wp + "inline").ToArray();
                expected = drawings.Select(d => (string)d.Element(wp + "docPr")?.Attribute("id")).ToArray();
                expectedCrops = drawings.Select(d => d.Descendants(a + "srcRect").SingleOrDefault())
                    .Select(r => string.Join(",", new[] { "l", "t", "r", "b" }.Select(n => (int?)r?.Attribute(n) ?? 0))).ToArray();
            }
            var previous = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            try {
                for (int run = 0; run < (verifyCrops || verifyResume ? 1 : 3); run++) {
                    WordInterop.Application app = null;
                    WordInterop.Document document = null;
                    try {
                        app = new WordInterop.Application { Visible = false };
                        document = app.Documents.Open(copy, ReadOnly: true, AddToRecentFiles: false, Visible: false);
                        bool saved = document.Saved;
                        var memory = Process.GetCurrentProcess().PrivateMemorySize64;
                        var clock = Stopwatch.StartNew();
                        using (var initial = new PictureIndexEntry { Range = document.InlineShapes[1].Range.Duplicate, Inline = true }) {
                            var snapshot = initial.Read(Guid.NewGuid());
                            Console.WriteLine("PreflightMs=" + clock.ElapsedMilliseconds);
                            clock.Restart();
                            WordLens.Viewer.ImagePipeline.Decode(snapshot, CancellationToken.None);
                            Console.WriteLine("FirstDecodeMs=" + clock.ElapsedMilliseconds);
                        }
                        var builder = new PictureIndexBuilder();
                        var task = builder.Build(app, document, Dispatcher.CurrentDispatcher, CancellationToken.None);
                        while (!task.IsCompleted) {
                            PumpViewer(10);
                        }

                        var entries = task.GetAwaiter().GetResult();
                        try {
                            var ordered = entries.OrderBy(e => e.Position).ThenBy(e => e.Order).ToArray();
                            Check(ordered.Length == 439 && ordered.Select(e => e.DrawingId).SequenceEqual(expected),
                                "All 439 source drawing identities and order match");
                            Check(builder.ExportCount == 14 && builder.FallbackCount == 0, "Large fixture uses 14 blocks without fallback");
                            Console.WriteLine("Run=" + run + " IndexMs=" + builder.ElapsedMilliseconds +
                                " EnumerationMs=" + builder.EnumerationMilliseconds + " ExportMs=" + builder.ExportMilliseconds +
                                " ParseMs=" + builder.ParseMilliseconds + " MaxUiBatchMs=" + builder.MaxBatchMilliseconds +
                                " MaxExportMs=" + builder.MaxExportMilliseconds + " PrivateMemoryDelta=" +
                                (Process.GetCurrentProcess().PrivateMemorySize64 - memory));
                            Check(document.ReadOnly && document.Saved == saved, "Read-only fixture save state preserved");
                            if (verifyResume) {
                                InFlightIndexResume(app, document, ResumeIdentities(ordered), builder.ExportCount, 7);
                                Check(document.ReadOnly && document.Saved == saved, "Large resumed fixture save state preserved");
                            }
                            if (verifyCrops) {
                                clock.Restart();
                                for (int i = 0; i < ordered.Length; i++) {
                                    var crop = ordered[i].Read(Guid.NewGuid()).Crop;
                                    string actual = string.Join(",", crop.Left, crop.Top, crop.Right, crop.Bottom);
                                    if (actual != expectedCrops[i]) {
                                        throw new Exception("Crop mismatch at ordinal " + i);
                                    }

                                    if ((i + 1) % 50 == 0) {
                                        Console.WriteLine("CropsVerified=" + (i + 1));
                                    }
                                }
                                Check(true, "All 439 indexed images retain source crop on normal navigation read");
                                Console.WriteLine("CropVerificationMs=" + clock.ElapsedMilliseconds);
                            }
                        }
                        finally {
                            foreach (var entry in entries) {
                                entry.Dispose();
                            }
                        }
                    }
                    finally {
                        if (document != null) {
                            document.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                        }

                        if (app != null) {
                            app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                        }
                    }
                }
            }
            finally {
                SynchronizationContext.SetSynchronizationContext(previous);
                File.Delete(copy);
                using (var hash = SHA256.Create())
                using (var stream = File.OpenRead(source)) {
                    Check(before.SequenceEqual(hash.ComputeHash(stream)), "Original debug document SHA256 unchanged");
                }
            }
        }
    }
}