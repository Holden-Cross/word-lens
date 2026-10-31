using System;
using System.Globalization;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Interop;
using System.Windows.Threading;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static ViewerSession RuntimeSession(ViewerRuntime runtime, Func<ViewerWindow> factory = null,
            Func<Action, int, Task> onWord = null, Action ended = null, Action enabled = null) {
            var host = Dispatcher.CurrentDispatcher;
            return new ViewerSession(runtime, IntPtr.Zero, CultureInfo.GetCultureInfo("en"), null,
                onWord ?? ((action, version) => host.InvokeAsync(action).Task),
                direction => { }, () => { }, () => { }, () => { }, token => null,
                () => { }, enabled ?? (() => { }), ended ?? (() => { }), message => { }, createWindow: factory);
        }

        private static void ViewerRuntimeTests() {
            using (var runtime = new ViewerRuntime()) {
                var first = RuntimeSession(runtime);
                ViewerWindow original = SessionRead(first, w => w);
                int thread = SessionRead(first, w => Thread.CurrentThread.ManagedThreadId);
                IntPtr oldHandle = SessionRead(first, w => new WindowInteropHelper(w).Handle);
                Check(DpiContextsEqual(DpiGetWindowContext(oldHandle), new IntPtr(-4)), "Runtime creates PMv2 preview HWND");
                SessionClose(first);
                Check(!runtime.Stopped.IsCompleted && !CloseIsWindow(oldHandle), "Closing a session destroys its HWND and keeps runtime alive");
                Check(typeof(ViewerWindow).GetField("NavigateRequested", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(original) == null,
                    "Closed window releases session callbacks");
                var second = RuntimeSession(runtime);
                try {
                    Check(SessionRead(second, w => DpiContextsEqual(DpiGetWindowContext(new WindowInteropHelper(w).Handle), new IntPtr(-4))),
                        "Reused runtime creates each new HWND in PMv2 context");
                    Check(SessionRead(second, w => Thread.CurrentThread.ManagedThreadId == thread &&
                        w.Dispatcher == original.Dispatcher && !ReferenceEquals(w, original)),
                        "Reopening uses the same STA and Dispatcher with a new window");
                    var bitmap = TransitionBitmap();
                    bitmap.Freeze();
                    var late = first.SetImageAsync(bitmap, 1);
                    WaitUntil(() => late.IsCompleted);
                    Check(!late.GetAwaiter().GetResult() && SessionRead(second, w => TransitionField<bool>(w, "imageLoading")),
                        "Old session cannot publish into the replacement window");
                }
                finally { SessionClose(second); }
                runtime.Dispose();
                WaitUntil(() => runtime.Stopped.IsCompleted);
            }
            RuntimeDrainingSessionTest();
            RuntimeFailureTest();
            RuntimeShutdownWithoutWordTest();
            RuntimeDisposeDuringCreationTest();
        }

        private static void RuntimeDrainingSessionTest() {
            using (var runtime = new ViewerRuntime()) {
                var first = RuntimeSession(runtime);
                ViewerSession second = null;
                try {
                    SessionDo(first, w => typeof(ViewerWindow).GetMethod("StartOperation", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(w, null));
                    first.CloseImmediately();
                    WaitUntil(() => TransitionField<bool>(first, "closed"));
                    second = RuntimeSession(runtime);
                    Check(SessionRead(second, w => w.IsVisible) && !first.Stopped.IsCompleted,
                        "New window opens while old session operations drain");
                    SessionDo(first, w => typeof(ViewerWindow).GetMethod("EndOperation", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(w, null));
                    WaitUntil(() => first.Stopped.IsCompleted);
                    Check(SessionRead(second, w => w.IsVisible) && !runtime.Stopped.IsCompleted,
                        "Old operation completion leaves replacement window and runtime alive");
                }
                finally {
                    if (!first.Stopped.IsCompleted) {
                        SessionDo(first, w => typeof(ViewerWindow).GetMethod("EndOperation", BindingFlags.Instance | BindingFlags.NonPublic).Invoke(w, null));
                    }
                    SessionClose(first);
                    SessionClose(second);
                    runtime.Dispose();
                    WaitUntil(() => runtime.Stopped.IsCompleted);
                }
            }
        }

        private static void RuntimeFailureTest() {
            using (var runtime = new ViewerRuntime()) {
                int ended = 0, enabled = 0;
                var broken = RuntimeSession(runtime, () => throw new InvalidOperationException("Window construction failure"),
                    ended: () => ended++, enabled: () => enabled++);
                WaitUntil(() => broken.Stopped.IsCompleted && ended == 1);
                Check(broken.Ready.IsFaulted && enabled == 1 && !runtime.IsStopping,
                    "Window construction failure ends only its session");
                _ = broken.Ready.Exception;
                var good = RuntimeSession(runtime, ended: () => ended++, enabled: () => enabled++);
                SessionDo(good, w => w.Dispatcher.BeginInvoke(new Action(() => throw new InvalidOperationException("Injected dispatcher failure"))));
                WaitUntil(() => runtime.Stopped.IsCompleted && good.Stopped.IsCompleted && ended == 2);
                Check(runtime.IsStopping && enabled == 2, "Unhandled dispatcher failure restores source and retires runtime");
                var rejected = RuntimeSession(runtime);
                WaitUntil(() => rejected.Stopped.IsCompleted);
                Check(rejected.Ready.IsFaulted, "Retired runtime rejects new sessions");
                _ = rejected.Ready.Exception;
            }
            using (var replacement = new ViewerRuntime()) {
                var session = RuntimeSession(replacement);
                Check(SessionRead(session, w => w.IsVisible), "Fresh runtime can open after runtime failure");
                SessionClose(session);
                replacement.Dispose();
                WaitUntil(() => replacement.Stopped.IsCompleted);
            }
        }

        private static void RuntimeShutdownWithoutWordTest() {
            var blocked = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            using (var runtime = new ViewerRuntime()) {
                var session = RuntimeSession(runtime, onWord: async (action, version) => { await blocked.Task; action(); });
                try {
                    SessionDo(session, w => { w.AnimationOverride = false; w.Close(); });
                    runtime.Dispose();
                    Check(runtime.Stopped.Wait(3000) && session.Stopped.IsCompleted,
                        "Runtime shutdown needs no acknowledgement from blocked Word dispatcher");
                }
                finally { blocked.TrySetResult(true); }
            }
        }

        private static void RuntimeDisposeDuringCreationTest() {
            using (var constructing = new ManualResetEventSlim())
            using (var release = new ManualResetEventSlim())
            using (var runtime = new ViewerRuntime()) {
                var session = RuntimeSession(runtime, () => {
                    constructing.Set();
                    if (!release.Wait(3000)) {
                        throw new TimeoutException("Construction gate");
                    }
                    return new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"));
                });
                try {
                    Check(constructing.Wait(3000), "Runtime construction gate entered");
                    runtime.Dispose();
                    release.Set();
                    WaitUntil(() => runtime.Stopped.IsCompleted && session.Stopped.IsCompleted);
                    Check(session.IsClosing, "Shutdown during window construction drains the pending session");
                }
                finally { release.Set(); }
            }
        }
    }
}