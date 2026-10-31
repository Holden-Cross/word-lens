using System;
using System.Globalization;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using WordLens.Viewer;
using WordLens.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static ViewerRuntime testRuntime;
        private static ViewerRuntime TestRuntime => testRuntime ?? (testRuntime = new ViewerRuntime());
        // Tests pump the Word dispatcher while awaiting the preview; production never waits synchronously.
        private static T SessionRead<T>(ViewerSession session, Func<ViewerWindow, T> read) {
            var task = session.InvokeAsync(read);
            WaitUntil(() => task.IsCompleted);
            return task.GetAwaiter().GetResult();
        }
        private static void SessionDo(ViewerSession session, Action<ViewerWindow> action) =>
            SessionRead(session, w => { action(w); return true; });
        private static T TransitionField<T>(ViewerSession session, string name) => SessionRead(session, w => TransitionField<T>(w, name));
        private static bool SessionHasTransition(ViewerSession session) => SessionRead(session, w => FindVisual<Border>(w, "TransitionPicture") != null);
        private static void SessionClose(ViewerSession session) {
            if (session == null) {
                return;
            }
            session.CloseImmediately();
            WaitUntil(() => session.Stopped.IsCompleted);
            PumpViewer(20);
        }
        private static ViewerSession TestSession(WordController controller = null, Action stopWork = null,
            Func<CancellationToken, System.Windows.Rect?> target = null) {
            var dispatcher = Dispatcher.CurrentDispatcher;
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            void Call(string name, params object[] args) => typeof(WordController).GetMethod(name, flags).Invoke(controller, args);
            var session = new ViewerSession(TestRuntime, IntPtr.Zero, CultureInfo.GetCultureInfo("en"), null,
                (action, version) => dispatcher.InvokeAsync(action).Task,
                direction => { if (controller != null) { Call("Navigate", direction); } },
                () => { }, () => { }, () => { }, target ?? (token => null),
                () => { if (controller != null) { Call("BeginClosing"); } },
                () => { if (controller != null) { Call("EnableSource"); } },
                () => { if (controller != null) { Call("EndSession"); } }, message => Console.WriteLine("IndependentPreview " + message),
                stopWork: stopWork);
            WaitUntil(() => session.Ready.IsCompleted);
            session.Ready.GetAwaiter().GetResult();
            return session;
        }
        private static void ViewerThreadTests() {
            ViewerWarmupTests();
            ViewerRuntimeTests();
            BeforeReadyImageMessagesTest();
            LocatePreparationCloseTest();
            for (int run = 0; run < 3; run++) {
                var session = TestSession();
                var started = new ManualResetEventSlim();
                int frames = 0, finished = 0;
                try {
                    int hostThread = Thread.CurrentThread.ManagedThreadId;
                    Check(SessionRead(session, w => Thread.CurrentThread.ManagedThreadId != hostThread &&
                        Thread.CurrentThread.GetApartmentState() == ApartmentState.STA), "Preview owns an independent STA");
                    var bitmap = TransitionBitmap();
                    bitmap.Freeze();
                    var setup = session.InvokeAsync(w => {
                        w.AnimationOverride = true;
                        EventHandler render = null;
                        render = (s, e) => {
                            Interlocked.Increment(ref frames);
                            if (TransitionField<bool>(w, "presentationSettled")) {
                                CompositionTarget.Rendering -= render;
                                Interlocked.Exchange(ref finished, 1);
                            }
                            started.Set();
                        };
                        CompositionTarget.Rendering += render;
                        w.SetImage(bitmap);
                        w.UpdateLayout();
                    });
                    // Intentionally do not pump the host thread during the entire entrance.
                    Check(started.Wait(3000), "Independent preview starts without host pumping");
                    Thread.Sleep(500);
                    Check(Volatile.Read(ref finished) == 1 && Volatile.Read(ref frames) >= 3,
                        "Entrance produces intermediate frames and completes while host is blocked");
                    setup.GetAwaiter().GetResult();
                    SessionDo(session, w => w.Close());
                    WaitUntil(() => session.Stopped.IsCompleted);
                }
                finally { SessionClose(session); started.Dispose(); }
            }
            AsyncCloseTargetTests();
            CancelWorkBeforeHostCloseTest();
            BlockedCloseHandoffTest();
            FailedPreviewStartupTest();
            PendingOperationShutdownTest();
            ImageMessageVersionTest();
            CompletedHandoffTest();
        }
        private static void BeforeReadyImageMessagesTest() {
            var host = Dispatcher.CurrentDispatcher;
            using (var constructing = new ManualResetEventSlim())
            using (var release = new ManualResetEventSlim()) {
                var session = new ViewerSession(TestRuntime, IntPtr.Zero, CultureInfo.GetCultureInfo("en"), null,
                    (action, version) => host.InvokeAsync(action).Task,
                    direction => { }, () => { }, () => { }, () => { }, token => null,
                    () => { }, () => { }, () => { }, message => { },
                    createWindow: () => {
                        constructing.Set();
                        if (!release.Wait(3000)) {
                            throw new TimeoutException("Window test gate");
                        }
                        return new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en"), null);
                    });
                try {
                    Check(constructing.Wait(3000), "Window construction held before Ready");
                    var bitmap = TransitionBitmap();
                    bitmap.Freeze();
                    session.SetLoading(1);
                    session.SetError("LoadFailed");
                    session.SetLoading(2);
                    var image = session.SetImageAsync(bitmap, 2);
                    Check(!image.IsCompleted, "Prepared image waits for window creation");
                    release.Set();
                    WaitUntil(() => image.IsCompleted);
                    Check(image.GetAwaiter().GetResult(), "Before-Ready messages preserve image version order");
                    Check(SessionRead(session, w => !TransitionField<bool>(w, "imageLoading") &&
                        TransitionField<string>(w, "statusKey") == null), "Queued loading/error cannot overwrite prepared image");
                }
                finally { release.Set(); SessionClose(session); }
            }
        }
        private static void AsyncCloseTargetTests() {
            foreach (string mode in new[] { "fast", "late", "null", "invalid", "throw", "after", "forced", "resize" }) {
                var session = TestSession();
                var late = new TaskCompletionSource<System.Windows.Rect?>(TaskCreationOptions.RunContinuationsAsynchronously);
                CancellationToken lookupToken = default(CancellationToken);
                int closed = 0, before = 0, returned = 0, movingFrames = 0;
                double joinOpacity = -1;
                var clock = new System.Diagnostics.Stopwatch();
                try {
                    SessionDo(session, w => {
                        w.AnimationOverride = true;
                        w.SetImage(TransitionBitmap());
                        w.UpdateLayout();
                        w.CloseTargetRequestedAsync = token => { lookupToken = token; return late.Task; };
                        w.BeforeFinalClose += () => Interlocked.Increment(ref before);
                        EventHandler render = (s, e) => {
                            if (returned == 1 && TransitionField<ScaleTransform>(w, "transitionScale") != null &&
                                TransitionField<ScaleTransform>(w, "transitionScale").ScaleX < .95 &&
                                Math.Abs(TransitionField<TranslateTransform>(w, "transitionCenter").X -
                                    FindVisual<System.Windows.Controls.Grid>(w, "ImageCanvas").ActualWidth / 2) > 5) {
                                Interlocked.Increment(ref movingFrames);
                            }
                        };
                        CompositionTarget.Rendering += render;
                        w.Closed += (s, e) => {
                            CompositionTarget.Rendering -= render;
                            clock.Stop();
                            Interlocked.Increment(ref closed);
                        };
                        w.TransitionMeasured += message => {
                            if (message.StartsWith("CloseTarget=LateReturn", StringComparison.Ordinal)) {
                                joinOpacity = FindVisual<Border>(w, "TransitionPicture").Opacity;
                                Interlocked.Increment(ref returned);
                            }
                        };
                    });
                    WaitUntil(() => TransitionField<bool>(session, "presentationSettled"));
                    if (mode == "fast") {
                        late.SetResult(TransitionSource());
                    }
                    clock.Start();
                    SessionDo(session, w => w.Close());
                    SessionDo(session, w => w.Close()); // Repeated requests must not restart lookup/exit.
                    if (mode == "fast") {
                        PumpViewer(120);
                        Check(SessionRead(session, w => TransitionField<ScaleTransform>(w, "transitionScale").ScaleX < .95),
                            "Fast target starts return without fallback");
                    }
                    else {
                        PumpViewer(150);
                        double opacity = SessionRead(session, w => FindVisual<Border>(w, "TransitionPicture").Opacity);
                        Check(!lookupToken.IsCancellationRequested, "Slow target stays available during exit: " + mode);
                        Check(opacity > 0 && opacity < 1, "Slow target starts visible fade: " + mode);
                        if (mode == "forced") {
                            SessionDo(session, w => w.CloseImmediately());
                        }
                        if (mode == "resize") {
                            SessionDo(session, w => { w.Width -= 20; w.UpdateLayout(); });
                            Check(lookupToken.IsCancellationRequested, "Resize cancels pending return target");
                        }
                        if (mode == "throw") {
                            late.SetException(new InvalidOperationException("Target unavailable"));
                        }
                        else if (mode == "null") {
                            late.SetResult(null);
                        }
                        else if (mode == "invalid") {
                            late.SetResult(new System.Windows.Rect(-1e6, 0, 100, 80));
                        }
                        else if (mode != "after") {
                            late.SetResult(TransitionSource());
                        }
                        if (mode == "late") {
                            WaitUntil(() => Volatile.Read(ref returned) == 1);
                            Check(joinOpacity > 0 && joinOpacity <= opacity + .01, "Late return preserves current opacity without flashing");
                        }
                    }
                    WaitUntil(() => session.Stopped.IsCompleted);
                    Check(lookupToken.IsCancellationRequested && closed == 1 && before == 1, "Target close lifecycle exactly once: " + mode);
                    if (mode == "late") {
                        Check(movingFrames >= 2, "Target arriving after 80ms produces translation and scale frames");
                        Check(clock.ElapsedMilliseconds < 600, "Late return keeps original exit deadline: " + clock.ElapsedMilliseconds);
                    }
                    if (mode == "after") {
                        late.SetResult(TransitionSource());
                        PumpViewer(50);
                    }
                    Check(returned == (mode == "late" ? 1 : 0), "Only usable target during exit can join return: " + mode);
                }
                finally { late.TrySetResult(null); SessionClose(session); }
            }
        }
        private static void CancelWorkBeforeHostCloseTest() {
            using (var work = new CancellationTokenSource()) {
                var session = TestSession(stopWork: () => work.Cancel(), target: token => TransitionSource());
                try {
                    SessionDo(session, w => { w.AnimationOverride = true; w.SetImage(TransitionBitmap()); w.UpdateLayout(); });
                    WaitUntil(() => TransitionField<bool>(session, "presentationSettled"));
                    var close = session.InvokeAsync(w => w.Close());
                    Thread.Sleep(200); // Simulate synchronous Word indexing immediately after entrance.
                    Check(work.IsCancellationRequested && close.IsCompleted,
                        "Close cancels indexing before blocked Word thread can process lifecycle callbacks");
                    Check(SessionHasTransition(session), "Exit remains responsive while Word target is delayed");
                    PumpViewer(70);
                    Check(SessionRead(session, w => TransitionField<ScaleTransform>(w, "transitionScale").ScaleX < .95),
                        "Return joins after blocked Word dispatcher resumes");
                    WaitUntil(() => session.Stopped.IsCompleted);
                }
                finally { SessionClose(session); }
            }
        }
        private static void BlockedCloseHandoffTest() {
            var session = TestSession();
            try {
                SessionDo(session, w => w.AnimationOverride = true);
                var closing = session.InvokeAsync(w => w.Close());
                Thread.Sleep(600); // The owner cannot acknowledge re-enabling during this period.
                Check(!session.Stopped.IsCompleted, "Preview HWND survives until owner handoff acknowledgement");
                // A query of the preview itself completes even though the owner is still blocked.
                var responsive = session.InvokeAsync(w => w.IsClosing && TransitionField<bool>(w, "finalHandoffPending"));
                Check(responsive.Wait(2000) && responsive.Result, "Preview dispatcher remains responsive while final handoff waits");
                WaitUntil(() => session.Stopped.IsCompleted);
                closing.GetAwaiter().GetResult();
            }
            finally { SessionClose(session); }
        }
        private static void FailedPreviewStartupTest() {
            var dispatcher = Dispatcher.CurrentDispatcher;
            int enabled = 0, ended = 0;
            var session = new ViewerSession(TestRuntime, IntPtr.Zero, CultureInfo.GetCultureInfo("en"), null,
                (action, version) => dispatcher.InvokeAsync(action).Task,
                direction => { }, () => { }, () => { }, () => { }, token => null,
                () => { }, () => enabled++, () => ended++, message => { },
                () => throw new InvalidOperationException("Injected startup failure"));
            WaitUntil(() => session.Stopped.IsCompleted && ended == 1);
            Check(session.Ready.IsFaulted && enabled == 1 && session.IsClosing, "Startup failure enables source and ends session without stopping runtime");
            _ = session.Ready.Exception; // Observe the injected failure.
        }
        private static void PendingOperationShutdownTest() {
            var session = TestSession();
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            try {
                SessionDo(session, w => typeof(ViewerWindow).GetMethod("StartOperation", flags).Invoke(w, null));
                session.CloseImmediately();
                WaitUntil(() => TransitionField<bool>(session, "closed"));
                Check(!session.Stopped.IsCompleted, "Closed session waits for pending operation cleanup");
                SessionDo(session, w => typeof(ViewerWindow).GetMethod("EndOperation", flags).Invoke(w, null));
                WaitUntil(() => session.Stopped.IsCompleted);
            }
            finally { SessionClose(session); }
        }
        private static void ImageMessageVersionTest() {
            var session = TestSession();
            try {
                var bitmap = TransitionBitmap();
                bitmap.Freeze();
                session.SetLoading(2);
                var stale = session.SetImageAsync(bitmap, 1);
                WaitUntil(() => stale.IsCompleted);
                Check(!stale.GetAwaiter().GetResult(), "Preview rejects late image from an older request");
                var current = session.SetImageAsync(bitmap, 2);
                WaitUntil(() => current.IsCompleted);
                Check(current.GetAwaiter().GetResult(), "Preview acknowledges current frozen image on its STA");
                SessionDo(session, w => w.Close());
                var afterClose = session.SetImageAsync(bitmap, 2);
                WaitUntil(() => afterClose.IsCompleted);
                Check(!afterClose.GetAwaiter().GetResult(), "Closing preview rejects a late current image");
            }
            finally { SessionClose(session); }
        }
        private static void LocatePreparationCloseTest() {
            var host = Dispatcher.CurrentDispatcher;
            var gate = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            int submitted = 0, enabled = 0, ended = 0, stopped = 0;
            var session = new ViewerSession(TestRuntime, IntPtr.Zero, CultureInfo.GetCultureInfo("en"), null,
                async (action, version) => { await gate.Task; await host.InvokeAsync(action).Task; },
                direction => { }, () => { }, () => { }, () => { }, token => null,
                () => { }, () => enabled++, () => ended++, message => { },
                locate: (version, clicked) => submitted++, stopWork: () => System.Threading.Interlocked.Increment(ref stopped));
            try {
                WaitUntil(() => session.Ready.IsCompleted);
                double closingMs = double.MaxValue;
                SessionDo(session, w => {
                    w.AnimationOverride = false;
                    w.SetImage(TransitionBitmap());
                    var clock = System.Diagnostics.Stopwatch.StartNew();
                    w.ClosingStarted += () => closingMs = clock.Elapsed.TotalMilliseconds;
                    FindVisual<Button>(w, "LocateButton").RaiseEvent(new System.Windows.RoutedEventArgs(Button.ClickEvent));
                });
                Check(session.IsClosing && closingMs < 100 && stopped == 1 && submitted == 0,
                    "Locate starts closing within 100ms and cancels work even while Word is busy");
                Check(enabled == 0 && !session.Stopped.IsCompleted, "Final close still acknowledges enabling Word");
                gate.SetResult(true);
                WaitUntil(() => session.Stopped.IsCompleted && ended == 1);
                Check(enabled == 1 && submitted == 1, "Lightweight locate is submitted once before source handoff");
            }
            finally { gate.TrySetResult(true); SessionClose(session); }
        }
        private static void CompletedHandoffTest() {
            var session = TestSession();
            try {
                SessionDo(session, w => {
                    w.AnimationOverride = false;
                    w.BeforeFinalCloseAsync = () => Task.CompletedTask;
                    w.Close();
                });
                WaitUntil(() => session.Stopped.IsCompleted);
                Check(session.IsClosing, "Completed handoff does not reenter Window.Close");
            }
            finally { SessionClose(session); }
        }
    }
}