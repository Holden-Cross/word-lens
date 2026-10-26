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
        private static ViewerSession TestSession(WordController controller = null) {
            var dispatcher = Dispatcher.CurrentDispatcher;
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            void Call(string name, params object[] args) => typeof(WordController).GetMethod(name, flags).Invoke(controller, args);
            var session = new ViewerSession(IntPtr.Zero, CultureInfo.GetCultureInfo("en"), null,
                (action, version) => dispatcher.InvokeAsync(action).Task,
                direction => { if (controller != null) { Call("Navigate", direction); } },
                () => { }, () => { }, () => { }, token => null,
                () => { if (controller != null) { Call("BeginClosing"); } },
                () => { if (controller != null) { Call("EnableSource"); } },
                () => { if (controller != null) { Call("EndSession"); } }, message => Console.WriteLine("IndependentPreview " + message));
            WaitUntil(() => session.Ready.IsCompleted);
            session.Ready.GetAwaiter().GetResult();
            return session;
        }
        private static void ViewerThreadTests() {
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
            BlockedCloseHandoffTest();
            FailedPreviewStartupTest();
            PendingOperationShutdownTest();
            ImageMessageVersionTest();
            CompletedHandoffTest();
        }
        private static void AsyncCloseTargetTests() {
            var session = TestSession();
            var late = new TaskCompletionSource<System.Windows.Rect?>(TaskCreationOptions.RunContinuationsAsynchronously);
            CancellationToken lookupToken = default(CancellationToken);
            try {
                SessionDo(session, w => {
                    w.AnimationOverride = true;
                    w.SetImage(TransitionBitmap());
                    w.UpdateLayout();
                    w.CloseTargetRequestedAsync = token => { lookupToken = token; return late.Task; };
                });
                WaitUntil(() => TransitionField<bool>(session, "presentationSettled"));
                SessionDo(session, w => w.Close());
                PumpViewer(150);
                Check(lookupToken.IsCancellationRequested && SessionHasTransition(session), "Slow target lookup cancels at deadline and starts fade");
                late.SetResult(TransitionSource());
                WaitUntil(() => session.Stopped.IsCompleted);
                Check(session.IsClosing, "Late target cannot revive a closing preview");
            }
            finally { late.TrySetResult(null); SessionClose(session); }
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
            var session = new ViewerSession(IntPtr.Zero, CultureInfo.GetCultureInfo("en"), null,
                (action, version) => dispatcher.InvokeAsync(action).Task,
                direction => { }, () => { }, () => { }, () => { }, token => null,
                () => { }, () => enabled++, () => ended++, message => { },
                () => throw new InvalidOperationException("Injected startup failure"));
            WaitUntil(() => session.Stopped.IsCompleted && ended == 1);
            Check(session.Ready.IsFaulted && enabled == 1 && session.IsClosing, "Startup failure enables source, ends session and stops thread");
            _ = session.Ready.Exception; // Observe the injected failure.
        }
        private static void PendingOperationShutdownTest() {
            var session = TestSession();
            var flags = BindingFlags.Instance | BindingFlags.NonPublic;
            try {
                SessionDo(session, w => typeof(ViewerWindow).GetMethod("StartOperation", flags).Invoke(w, null));
                session.CloseImmediately();
                WaitUntil(() => TransitionField<bool>(session, "closed"));
                Check(!session.Stopped.IsCompleted, "Closed preview keeps dispatcher alive for pending operation cleanup");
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