using System;
using System.Collections.Generic;
using System.Diagnostics;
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
        [DllImport("user32.dll", EntryPoint = "SetCursorPos")]
        private static extern bool StartupSetCursorPos(int x, int y);

        // Also runs against the previous implementation to measure the same event-to-render path.
        private static void StartupPerformanceProbe(bool warmupEnabled = true, string onlyScenario = null) {
            ColdSetProcessDpiAware();
            if (onlyScenario != null && onlyScenario != "ordinary" && onlyScenario != "large" && onlyScenario != "paragraph") {
                throw new ArgumentException("Unknown startup scenario");
            }
            string directory = Path.Combine(Path.GetTempPath(), "WordLensOpening-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            var previous = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            WordInterop.Application app = null;
            try {
                app = new WordInterop.Application { Visible = true };
                foreach (string scenario in onlyScenario == null ? new[] { "ordinary", "large", "paragraph" } : new[] { onlyScenario }) {
                    string path = Path.Combine(directory, scenario + ".png");
                    CreateColdFixture(path, scenario == "large");
                    var doc = app.Documents.Add();
                    try {
                        int count = scenario == "paragraph" ? 6 : 1;
                        for (int i = 0; i < count; i++) {
                            var picture = doc.InlineShapes.AddPicture(path, false, true, doc.Range(doc.Content.End - 1, doc.Content.End - 1));
                            picture.LockAspectRatio = Microsoft.Office.Core.MsoTriState.msoTrue;
                            picture.Width = 80;
                        }
                        doc.ActiveWindow.View.Type = WordInterop.WdViewType.wdPrintView;
                        doc.ActiveWindow.View.Zoom.Percentage = 100;
                        doc.Repaginate();
                        using (var controller = new WordController(app, warmupEnabled)) {
                            var windows = new List<double>();
                            var images = new List<double>();
                            for (int run = 0; run < 9; run++) {
                                doc.Activate();
                                var picture = doc.InlineShapes[1];
                                picture.Select();
                                doc.ActiveWindow.ScrollIntoView(picture.Range, true);
                                PumpViewer(80);
                                doc.ActiveWindow.GetPoint(out int left, out int top, out int w, out int h, picture.Range);
                                Check(StartupSetCursorPos(left + w / 2, top + h / 2), "Startup cursor targets selected picture");
                                object[] arguments = { app.Selection, false };
                                var clock = Stopwatch.StartNew();
                                typeof(WordController).GetMethod("BeforeDoubleClick", BindingFlags.Instance | BindingFlags.NonPublic)
                                    .Invoke(controller, arguments);
                                Check((bool)arguments[1], "Startup double-click accepted: " + scenario);
                                WaitUntil(() => ControllerField<ViewerSession>(controller, "viewer") != null);
                                var viewer = ControllerField<ViewerSession>(controller, "viewer");
                                try {
                                    var windowFrame = viewer.InvokeAsync(window => window.Dispatcher.InvokeAsync(
                                        () => clock.Elapsed.TotalMilliseconds, DispatcherPriority.ContextIdle).Task);
                                    WaitUntil(() => windowFrame.IsCompleted && windowFrame.GetAwaiter().GetResult().IsCompleted);
                                    double windowMs = windowFrame.GetAwaiter().GetResult().GetAwaiter().GetResult();
                                    WaitUntil(() => ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                                    double imageMs = SessionRead(viewer, window => clock.Elapsed.TotalMilliseconds);
                                    Console.WriteLine(string.Format(CultureInfo.InvariantCulture,
                                        "OpeningSample Scenario={0} Run={1} WindowMs={2:F1} ImageMs={3:F1}", scenario, run, windowMs, imageMs));
                                    if (run != 0) {
                                        windows.Add(windowMs);
                                        images.Add(imageMs);
                                    }
                                }
                                finally { SessionClose(viewer); }
                            }
                            windows.Sort();
                            images.Sort();
                            Console.WriteLine(string.Format(CultureInfo.InvariantCulture,
                                "OpeningSummary Scenario={0} WarmSamples={1} WindowMedianMs={2:F1} WindowP95Ms={3:F1} ImageMedianMs={4:F1} ImageP95Ms={5:F1}",
                                scenario, windows.Count, (windows[3] + windows[4]) / 2, windows[7], (images[3] + images[4]) / 2, images[7]));
                        }
                    }
                    finally { doc.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges); }
                }
            }
            finally {
                app?.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                SynchronizationContext.SetSynchronizationContext(previous);
                Directory.Delete(directory, true);
            }
        }
    }
}