using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Interop;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void ViewerWarmupTests() {
            int initialized = 0, activated = 0, rendered = 0;
            WeakReference temporary = null;
            IntPtr foreground = CloseForegroundWindow();
            using (var trace = new CloseForegroundTrace())
            using (var runtime = new ViewerRuntime(warmup: (dispatcher, token) => ViewerWarmup.RunAsync(dispatcher, token, null, (stage, window) => {
                Check(DpiContextsEqual(DpiGetThreadContext(), new IntPtr(-4)), "Warmup stays on PMv2 preview STA: " + stage);
                if (stage == "Constructed") {
                    temporary = new WeakReference(window);
                    window.SourceInitialized += (s, e) => initialized++;
                    window.Activated += (s, e) => activated++;
                }
                Check(new WindowInteropHelper(window).Handle == IntPtr.Zero && PresentationSource.FromVisual(window) == null &&
                    !window.IsVisible && !window.IsActive, "Warmup creates no HWND or visible window: " + stage);
                if (stage == "Rendered") {
                    rendered++;
                }
            }))) {
                WaitUntil(() => runtime.Warmup.IsCompleted);
                var result = runtime.Warmup.GetAwaiter().GetResult();
                Check(result.Status == ViewerWarmupStatus.Completed && rendered == 1, "Warmup completes resources, all three codecs and offscreen rendering");
                Check(initialized == 0 && activated == 0 && CloseForegroundWindow() == foreground && trace.Windows.Count == 0,
                    "Warmup preserves focus and foreground without source initialization");
                // Clear completed dispatcher work before checking temporary-window retention.
                for (int i = 0; i < 3 && temporary.IsAlive; i++) {
                    var idle = runtime.Ready.GetAwaiter().GetResult().InvokeAsync(() => { }, System.Windows.Threading.DispatcherPriority.ContextIdle);
                    WaitUntil(() => idle.Task.IsCompleted);
                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                    GC.Collect();
                }
                Check(!temporary.IsAlive, "Warmup releases its temporary window");
                var session = RuntimeSession(runtime);
                Check(SessionRead(session, w => w.IsVisible && w.State.Rotation == 0 && TransitionField<bool>(w, "imageLoading")),
                    "Real preview opens with independent state after warmup");
                SessionClose(session);
                runtime.Dispose();
                WaitUntil(() => runtime.Stopped.IsCompleted);
            }
            using (var entered = new ManualResetEventSlim())
            using (var runtime = new ViewerRuntime(warmup: async (dispatcher, token) => {
                entered.Set();
                await Task.Delay(Timeout.Infinite, token);
            })) {
                Check(entered.Wait(3000) && runtime.Ready.IsCompleted && !runtime.Warmup.IsCompleted,
                    "Dispatcher Ready does not wait for warmup completion");
                var session = RuntimeSession(runtime);
                Check(SessionRead(session, w => w.IsVisible), "Real preview does not wait for unfinished warmup");
                WaitUntil(() => runtime.Warmup.IsCompleted);
                Check(runtime.Warmup.Result.Status == ViewerWarmupStatus.Canceled && !runtime.IsStopping,
                    "First real preview cancels remaining warmup without retiring runtime");
                SessionClose(session);
                runtime.Dispose();
                WaitUntil(() => runtime.Stopped.IsCompleted);
            }
            foreach (string cancelAt in new[] { "Constructed", "Layout", "Rendered" }) {
                var assigned = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                ViewerRuntime runtime = null;
                int closed = 0;
                runtime = new ViewerRuntime(warmup: async (dispatcher, token) => {
                    await assigned.Task;
                    await ViewerWarmup.RunAsync(dispatcher, token, null, (stage, window) => {
                        if (stage == cancelAt) {
                            runtime.Dispose();
                        }
                        if (stage == "Closed") {
                            closed++;
                        }
                    });
                });
                using (runtime) {
                    assigned.SetResult(true);
                    WaitUntil(() => runtime.Stopped.IsCompleted && runtime.Warmup.IsCompleted);
                    Check(runtime.Warmup.Result.Status == ViewerWarmupStatus.Canceled && closed == 1,
                        "Shutdown cleans temporary window and finishes warmup: " + cancelAt);
                }
            }
            using (var runtime = new ViewerRuntime(warmup: (dispatcher, token) => ViewerWarmup.RunAsync(dispatcher, token, null,
                (stage, window) => { if (stage == "Layout") { throw new InvalidOperationException("Injected warmup failure"); } }))) {
                WaitUntil(() => runtime.Warmup.IsCompleted);
                Check(runtime.Warmup.Result.Status == ViewerWarmupStatus.Failed && runtime.Warmup.Result.ErrorType == nameof(InvalidOperationException) &&
                    !runtime.IsStopping, "Warmup failure is observed without retiring runtime");
                var session = RuntimeSession(runtime);
                Check(SessionRead(session, w => w.IsVisible), "Preview remains available after warmup failure");
                SessionClose(session);
                runtime.Dispose();
                WaitUntil(() => runtime.Stopped.IsCompleted);
            }
            using (var runtime = new ViewerRuntime(false)) {
                Check(runtime.Warmup.Result.Status == ViewerWarmupStatus.Disabled, "Internal switch disables warmup for baseline measurements");
                runtime.Dispose();
                WaitUntil(() => runtime.Stopped.IsCompleted);
            }
        }
    }
}