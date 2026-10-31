using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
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
        [DllImport("user32.dll", EntryPoint = "SetProcessDPIAware")]
        private static extern bool ColdSetProcessDpiAware();
        [DllImport("shcore.dll", EntryPoint = "GetProcessDpiAwareness")]
        private static extern int ColdGetProcessDpiAwareness(IntPtr process, out int awareness);

        private static int ColdDpiAwareness() {
            using (var process = Process.GetCurrentProcess()) {
                if (ColdGetProcessDpiAwareness(process.Handle, out int awareness) != 0) {
                    throw new InvalidOperationException("DPI query failed");
                }
                return awareness;
            }
        }
        private static void CreateColdFixture(string path, bool large) {
            int width = large ? 2600 : 640, height = large ? 1800 : 480;
            using (var bitmap = new Bitmap(width, height, PixelFormat.Format24bppRgb)) {
                var data = bitmap.LockBits(new Rectangle(0, 0, width, height), ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
                try {
                    var pixels = new byte[data.Stride * height];
                    new Random(137).NextBytes(pixels);
                    Marshal.Copy(pixels, 0, data.Scan0, pixels.Length);
                }
                finally { bitmap.UnlockBits(data); }
                // GDI+, not WPF: preparing the fixture must not prewarm the measured codecs/visuals.
                bitmap.Save(path, ImageFormat.Png);
            }
        }

        private static long PrivateBytes() {
            using (var process = Process.GetCurrentProcess()) {
                return process.PrivateMemorySize64;
            }
        }

        private static void ColdStartupSample(string mode, string scenario) {
            if (mode != "baseline" && mode != "ready" && mode != "immediate") {
                throw new ArgumentException("Unknown cold mode");
            }
            if (scenario != "ordinary" && scenario != "large" && scenario != "paragraph") {
                throw new ArgumentException("Unknown cold scenario");
            }
            // WPF otherwise changes this standalone test process from DPI-unaware
            // to system-aware during prewarm, racing the synthetic cursor coordinates.
            // Set the same final mode up front without touching WPF. Production Word
            // owns its own DPI mode and must never call this test-only helper.
            ColdSetProcessDpiAware();
            int initialDpi = ColdDpiAwareness();
            Check(initialDpi >= 1, "Cold test process has fixed DPI awareness");
            string directory = Path.Combine(Path.GetTempPath(), "WordLensCold-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            var previous = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            WordInterop.Application app = null;
            WordInterop.Document doc = null;
            try {
                string path = Path.Combine(directory, "fixture.png");
                CreateColdFixture(path, scenario == "large");
                app = new WordInterop.Application { Visible = true };
                doc = app.Documents.Add();
                for (int i = 0; i < (scenario == "paragraph" ? 6 : 1); i++) {
                    var picture = doc.InlineShapes.AddPicture(path, false, true, doc.Range(doc.Content.End - 1, doc.Content.End - 1));
                    picture.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoTrue;
                    picture.Width = 80;
                }
                var window = doc.ActiveWindow;
                window.View.Type = WordInterop.WdViewType.wdPrintView;
                window.View.Zoom.Percentage = 100;
                doc.Repaginate();
                void TargetPicture() {
                    doc.Activate();
                    var picture = doc.InlineShapes[1];
                    picture.Select();
                    window.ScrollIntoView(picture.Range, true);
                    PumpViewer(80);
                    window.GetPoint(out int left, out int top, out int width, out int height, picture.Range);
                    Check(StartupSetCursorPos(left + width / 2, top + height / 2), "Cold cursor targets selected picture");
                }
                TargetPicture();
                ViewportWindowProcess(new IntPtr(window.Hwnd), out uint wordPid);
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                long beforeBytes = PrivateBytes();
                var lead = Stopwatch.StartNew();
                var construction = Stopwatch.StartNew();
                using (var controller = new WordController(app, mode != "baseline")) {
                    double constructorMs = construction.Elapsed.TotalMilliseconds;
                    var runtime = ControllerField<ViewerRuntime>(controller, "viewerRuntime");
                    if (mode == "ready") {
                        WaitUntil(() => runtime.Warmup.IsCompleted);
                        Check(runtime.Warmup.Result.Status == ViewerWarmupStatus.Completed, "Cold sample waits for successful warmup");
                    }
                    long clickBytes = PrivateBytes();
                    double leadMs = lead.Elapsed.TotalMilliseconds;
                    double firstWindow = 0, firstImage = 0, repeatWindow = 0, repeatImage = 0;
                    string atClick = runtime.Warmup.IsCompleted ? runtime.Warmup.Result.Status.ToString() : "Running";
                    for (int run = 0; run < 2; run++) {
                        if (run != 0) {
                            TargetPicture();
                        }
                        Check(ColdDpiAwareness() == initialDpi, "Cold sample DPI awareness remains stable");
                        // Word's first layout can settle while the controller is being
                        // initialized. Target the current rectangle immediately before the click.
                        window.GetPoint(out int left, out int top, out int width, out int height, doc.InlineShapes[1].Range);
                        Check(StartupSetCursorPos(left + width / 2, top + height / 2), "Cold cursor uses current layout");
                        if (run == 0) {
                            leadMs = lead.Elapsed.TotalMilliseconds;
                            atClick = runtime.Warmup.IsCompleted ? runtime.Warmup.Result.Status.ToString() : "Running";
                        }
                        object[] arguments = { app.Selection, false };
                        var clock = Stopwatch.StartNew();
                        typeof(WordController).GetMethod("BeforeDoubleClick", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(controller, arguments);
                        Check((bool)arguments[1], "Cold double-click accepted");
                        WaitUntil(() => ControllerField<ViewerSession>(controller, "viewer") != null);
                        var viewer = ControllerField<ViewerSession>(controller, "viewer");
                        try {
                            var frame = viewer.InvokeAsync(w => w.Dispatcher.InvokeAsync(() => clock.Elapsed.TotalMilliseconds, DispatcherPriority.ContextIdle).Task);
                            WaitUntil(() => frame.IsCompleted && frame.GetAwaiter().GetResult().IsCompleted);
                            double windowMs = frame.GetAwaiter().GetResult().GetAwaiter().GetResult();
                            WaitUntil(() => ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                            double imageMs = SessionRead(viewer, w => clock.Elapsed.TotalMilliseconds);
                            if (run == 0) {
                                firstWindow = windowMs;
                                firstImage = imageMs;
                            }
                            else {
                                repeatWindow = windowMs;
                                repeatImage = imageMs;
                            }
                        }
                        finally { SessionClose(viewer); }
                    }
                    WaitUntil(() => runtime.Warmup.IsCompleted);
                    var result = runtime.Warmup.Result;
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                    Console.WriteLine(string.Format(CultureInfo.InvariantCulture,
                        "ColdSummary Mode={0} Scenario={1} TestPid={2} WordPid={3} ConstructorMs={4:F1} LeadMs={5:F1} AtClick={6} Status={7} WarmupMs={8:F1} FirstWindowMs={9:F1} FirstImageMs={10:F1} RepeatWindowMs={11:F1} RepeatImageMs={12:F1} ClickPrivateDeltaMiB={13:F2} SettledPrivateDeltaMiB={14:F2}",
                        mode, scenario, Process.GetCurrentProcess().Id, wordPid, constructorMs, leadMs, atClick, result.Status,
                        result.Milliseconds, firstWindow, firstImage, repeatWindow, repeatImage,
                        (clickBytes - beforeBytes) / 1048576.0, (PrivateBytes() - beforeBytes) / 1048576.0));
                    foreach (string stage in result.Stages) {
                        Console.WriteLine("ColdWarmupStage " + stage);
                    }
                    controller.Dispose();
                    WaitUntil(() => runtime.Stopped.IsCompleted);
                }
            }
            finally {
                doc?.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                app?.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                SynchronizationContext.SetSynchronizationContext(previous);
                Directory.Delete(directory, true);
            }
        }
    }
}