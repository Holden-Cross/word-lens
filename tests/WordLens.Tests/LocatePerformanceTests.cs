using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void LocatePerformanceProbe(bool cold = false) {
            string imagePath = Path.Combine(Path.GetTempPath(), "WordLensPerf-" + Guid.NewGuid().ToString("N") + ".jpg");
            using (var image = new Bitmap(1024, 768, PixelFormat.Format24bppRgb)) {
                var pixels = image.LockBits(new Rectangle(0, 0, image.Width, image.Height), ImageLockMode.WriteOnly, image.PixelFormat);
                var bytes = new byte[pixels.Stride * pixels.Height];
                new Random(1729).NextBytes(bytes);
                Marshal.Copy(bytes, 0, pixels.Scan0, bytes.Length);
                image.UnlockBits(pixels);
                image.Save(imagePath, ImageFormat.Jpeg);
            }
            var previous = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            var app = new WordInterop.Application { Visible = true };
            var initialDocument = app.Documents.Add();
            ViewportWindowProcess(new IntPtr(initialDocument.ActiveWindow.Hwnd), out uint performancePid);
            DateTime performanceStarted;
            using (var owner = Process.GetProcessById((int)performancePid)) {
                performanceStarted = owner.StartTime;
            }
            initialDocument.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
            var report = new List<string> {
                "# Locate performance", "", "Times in milliseconds. Recovery sampling lasts two seconds; CPU is Word process CPU time, not wall time.", "",
                "| Pages | Case | Total | Goto | Calls | Longest scroll | Frames | XML | Recovery P95 | Timeouts | Recovery CPU |",
                "| --- | --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: |"
            };
            try {
                foreach (int pages in cold ? new[] { 450 } : new[] { 50, 150, 450 }) {
                    string fixture = Path.GetFullPath("artifacts/locate-performance-" + pages + ".docx");
                    WritePerformanceFixture(fixture, imagePath, pages);
                    Console.WriteLine("PERF opening prebuilt fixture pages=" + pages);
                    WordInterop.Document doc = null;
                    uint ownedPid = performancePid;
                    using var watchdog = new System.Threading.Timer(_ => {
                        Console.Error.WriteLine("PERF timeout: test-owned Word PID=" + ownedPid + " pages=" + pages);
                        try {
                            using (var owner = Process.GetProcessById((int)ownedPid)) {
                                if (owner.StartTime == performanceStarted) {
                                    owner.Kill();
                                }
                            }
                        }
                        catch (Exception) { }
                    }, null, 60000, Timeout.Infinite);
                    try {
                        var opening = Stopwatch.StartNew();
                        doc = app.Documents.Open(fixture, AddToRecentFiles: false, ReadOnly: false, Visible: true);
                        Console.WriteLine("PERF opened pages=" + pages + " openMs=" + opening.ElapsedMilliseconds);
                        var window = doc.ActiveWindow;
                        window.View.Type = WordInterop.WdViewType.wdPrintView;
                        window.View.Zoom.Percentage = cold ? 150 : 100;
                        var first = doc.InlineShapes[1];
                        var last = doc.InlineShapes[doc.InlineShapes.Count];
                        var steps = new LocateStepCache();
                        foreach (string scenario in cold ? new[] { "optimized-cold", "optimized-repeat" } : new[] { "native-first-layout", "native-warm", "optimized-far", "optimized-repeat", "optimized-near", "optimized-up" }) {
                            watchdog.Change(20000, Timeout.Infinite);
                            Console.WriteLine("PERF begin pages=" + pages + " case=" + scenario);
                            bool reverse = scenario == "optimized-up";
                            var target = reverse ? first : last;
                            if (scenario != "optimized-repeat") {
                                window.ScrollIntoView((reverse ? last : first).Range, true);
                                if (scenario == "optimized-near") {
                                    window.ScrollIntoView(last.Range, true);
                                    window.SmallScroll(Up: 8);
                                }
                            }
                            PumpViewer(80);
                            if (scenario.StartsWith("native", StringComparison.Ordinal)) {
                                var clock = Stopwatch.StartNew();
                                window.ScrollIntoView(target.Range, true);
                                double elapsed = clock.Elapsed.TotalMilliseconds;
                                var recovery = SampleWordRecovery(window);
                                WaitUntil(() => recovery.IsCompleted);
                                var sample = recovery.GetAwaiter().GetResult();
                                report.Add(PerfRow(pages, scenario, elapsed, elapsed, 1, 0, 0, 0, sample));
                                continue;
                            }
                            var entry = new PictureIndexEntry { Range = target.Range.Duplicate, Inline = true, DrawingId = "native-reference" };
                            var anchor = LocateAnchor.Capture(entry);
                            entry.Dispose();
                            using (var operation = new LocateScroll(window, anchor, steps, Console.WriteLine)) {
                                operation.Start(true, () => true);
                                WaitUntil(() => operation.Completion.IsCompleted);
                                Check(operation.Outcome == "Completed" && operation.XmlExports == 0 && operation.NativeGotoCalls <= 1 && operation.CorrectionCalls <= 2,
                                    "Large-document locate has zero XML and bounded calls: " + pages + " " + scenario);
                                Check(operation.ScrollCalls <= 18, "Scroll work does not grow with page count: " + pages + " " + scenario);
                                Check(operation.NativeGotoMs <= 50 || operation.AnimationFrames == 0, "Slow native jump skips animation: " + pages + " " + scenario);
                                window.GetPoint(out int finalX, out int finalY, out int finalWidth, out int finalHeight, target.Range);
                                var viewport = SourceViewport.Viewport(window).Value;
                                Check(Math.Abs(finalY + finalHeight / 2.0 - viewport.Top - viewport.Height / 2) <= operation.MinimumScrollPixels + 12,
                                    "Large-document endpoint remains centered: " + pages + " " + scenario);
                                var recovery = SampleWordRecovery(window);
                                WaitUntil(() => recovery.IsCompleted);
                                var sample = recovery.GetAwaiter().GetResult();
                                report.Add(PerfRow(pages, scenario, operation.ElapsedMs, operation.NativeGotoMs, operation.ScrollCalls,
                                    operation.MaxScrollMs, operation.AnimationFrames, operation.XmlExports, sample));
                            }
                        }
                    }
                    finally { if (doc != null) { doc.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges); } }
                    Directory.CreateDirectory("artifacts");
                    File.WriteAllLines(cold ? "artifacts/locate-performance-cold.md" : "artifacts/locate-performance.md", report);
                }
            }
            finally {
                app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                SynchronizationContext.SetSynchronizationContext(previous);
                File.Delete(imagePath);
            }
        }

        private static void WritePerformanceFixture(string path, string imagePath, int pages) {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            var body = new StringBuilder();
            for (int page = 0; page < pages; page++) {
                body.Append("<w:p><w:r><w:t>PERFORMANCE PAGE " + (page + 1) + "</w:t></w:r></w:p>");
                if (page % 10 == 0 || page == pages - 1) {
                    body.Append("<w:p><w:r><w:drawing><wp:inline><wp:extent cx='2286000' cy='1714500'/><wp:docPr id='" + (page + 1) + "' name='Perf picture'/><wp:cNvGraphicFramePr/>" +
                        "<a:graphic><a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/picture'><pic:pic><pic:nvPicPr><pic:cNvPr id='0' name='fixture.jpeg'/><pic:cNvPicPr/></pic:nvPicPr>" +
                        "<pic:blipFill><a:blip r:embed='rIdImage'/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x='0' y='0'/><a:ext cx='2286000' cy='1714500'/></a:xfrm>" +
                        "<a:prstGeom prst='rect'><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>");
                }
                if (page % 25 == 0) {
                    body.Append("<w:tbl><w:tblPr><w:tblW w:w='4320' w:type='dxa'/><w:tblLayout w:type='fixed'/></w:tblPr><w:tblGrid><w:gridCol w:w='2160'/><w:gridCol w:w='2160'/></w:tblGrid>" +
                        "<w:tr><w:tc><w:tcPr><w:tcW w:w='2160' w:type='dxa'/></w:tcPr><w:p><w:r><w:t>Fixture table</w:t></w:r></w:p></w:tc>" +
                        "<w:tc><w:tcPr><w:tcW w:w='2160' w:type='dxa'/></w:tcPr><w:p><w:r><w:t>Performance data</w:t></w:r></w:p></w:tc></w:tr></w:tbl>");
                }
                for (int line = 0; line < 10; line++) {
                    body.Append("<w:p><w:pPr><w:spacing w:before='0' w:after='0' w:line='240'/></w:pPr><w:r><w:rPr><w:rFonts w:ascii='Calibri' w:hAnsi='Calibri'/><w:sz w:val='20'/></w:rPr><w:t>Sample document text mixed with photographs and tables.</w:t></w:r></w:p>");
                }
                if (page < pages - 1) {
                    body.Append("<w:p><w:r><w:br w:type='page'/></w:r></w:p>");
                }
            }
            body.Append("<w:sectPr><w:pgSz w:w='11906' w:h='16838'/><w:pgMar w:top='1440' w:right='1440' w:bottom='1440' w:left='1440'/></w:sectPr>");
            using (var file = File.Create(path))
            using (var zip = new ZipArchive(file, ZipArchiveMode.Create)) {
                WriteZipText(zip, "[Content_Types].xml", "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'><Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/><Default Extension='xml' ContentType='application/xml'/><Default Extension='jpeg' ContentType='image/jpeg'/><Override PartName='/word/document.xml' ContentType='application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'/></Types>");
                WriteZipText(zip, "_rels/.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rIdDocument' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument' Target='word/document.xml'/></Relationships>");
                WriteZipText(zip, "word/_rels/document.xml.rels", "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rIdImage' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/image' Target='media/fixture.jpeg'/></Relationships>");
                WriteZipText(zip, "word/document.xml", "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xmlns:wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:pic='http://schemas.openxmlformats.org/drawingml/2006/picture'><w:body>" + body + "</w:body></w:document>");
                using (var input = File.OpenRead(imagePath))
                using (var output = zip.CreateEntry("word/media/fixture.jpeg").Open()) {
                    input.CopyTo(output);
                }
            }
        }
        private static void WriteZipText(ZipArchive zip, string name, string content) {
            using (var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false))) {
                writer.Write(content);
            }
        }
        private static string PerfRow(int pages, string scenario, double total, double goTo, int calls, double longest, int frames, long xml, double[] recovery) {
            string row = string.Format(CultureInfo.InvariantCulture, "| {0} | {1} | {2:F1} | {3:F1} | {4} | {5:F1} | {6} | {7} | {8:F1} | {9} | {10:F1} |",
                pages, scenario, total, goTo, calls, longest, frames, xml, recovery[0], recovery[1], recovery[2]);
            Console.WriteLine("PERF " + row);
            return row;
        }
        private static async Task<double[]> SampleWordRecovery(WordInterop.Window window) {
            var handle = new IntPtr(window.Hwnd);
            ViewportWindowProcess(handle, out uint pid);
            using (var process = Process.GetProcessById((int)pid)) {
                TimeSpan cpu = process.TotalProcessorTime;
                var samples = new List<double>();
                int timeouts = 0;
                var clock = Stopwatch.StartNew();
                while (clock.ElapsedMilliseconds < 2000) {
                    double sample = await Task.Run(() => {
                        var probe = Stopwatch.StartNew();
                        IntPtr result = PerfSendMessageTimeout(handle, 0, IntPtr.Zero, IntPtr.Zero, 2, 100, out IntPtr ignored);
                        return result == IntPtr.Zero ? -1 : probe.Elapsed.TotalMilliseconds;
                    });
                    if (sample < 0) {
                        timeouts++;
                    }
                    else {
                        samples.Add(sample);
                    }
                    await Task.Delay(50);
                }
                samples.Sort();
                return new[] { samples.Count == 0 ? 100 : samples[(int)Math.Floor((samples.Count - 1) * .95)], (double)timeouts,
                    (process.TotalProcessorTime - cpu).TotalMilliseconds };
            }
        }
        [DllImport("user32.dll", EntryPoint = "SendMessageTimeoutW")]
        private static extern IntPtr PerfSendMessageTimeout(IntPtr hwnd, uint message, IntPtr wparam, IntPtr lparam, uint flags, uint timeout, out IntPtr result);
    }
}