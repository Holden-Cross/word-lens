using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;

namespace WordLens.Viewer {
    // One runtime belongs to the add-in controller, not to an individual window.
    internal sealed class ViewerRuntime : IDisposable {
        static ViewerRuntime() {
            ViewerDpi.Configure();
        }
        private readonly object gate = new object();
        private readonly HashSet<ViewerSession> sessions = new HashSet<ViewerSession>();
        private readonly TaskCompletionSource<Dispatcher> ready = new TaskCompletionSource<Dispatcher>(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource<bool> stopped = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        private bool stopping;
        private readonly CancellationTokenSource warmupCancellation = new CancellationTokenSource();
        internal Task<Dispatcher> Ready => ready.Task;
        internal Task Stopped => stopped.Task;
        internal Task<ViewerWarmupResult> Warmup {
            get;
        }
        internal double StartupMilliseconds {
            get; private set;
        }
        internal bool IsStopping {
            get {
                lock (gate) {
                    return stopping;
                }
            }
        }

        internal ViewerRuntime(bool warmupEnabled = true, Func<Dispatcher, CancellationToken, Task> warmup = null) {
            var clock = System.Diagnostics.Stopwatch.StartNew();
            var thread = new Thread(() => {
                Exception failure = null;
                Dispatcher dispatcher = null;
                try {
                    using (var dpi = new ViewerDpi()) {
                        dispatcher = Dispatcher.CurrentDispatcher;
                        SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(dispatcher));
                        dispatcher.UnhandledException += UnhandledException;
                        StartupMilliseconds = clock.Elapsed.TotalMilliseconds;
                        ready.TrySetResult(dispatcher);
                        Dispatcher.Run();
                    }
                }
                catch (Exception ex) { failure = ex; ready.TrySetException(ex); }
                finally {
                    CancelWarmup();
                    if (dispatcher != null) {
                        dispatcher.UnhandledException -= UnhandledException;
                    }
                    ViewerSession[] remaining;
                    lock (gate) {
                        stopping = true;
                        remaining = sessions.ToArray();
                    }
                    foreach (var session in remaining) {
                        session.DispatcherLost(failure ?? new OperationCanceledException("Preview dispatcher stopped."));
                    }
                    stopped.TrySetResult(true);
                }
            }) {
                IsBackground = true,
                Name = "WordLens preview"
            };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            Warmup = RunWarmupAsync(warmupEnabled, warmup);
        }

        private async Task<ViewerWarmupResult> RunWarmupAsync(bool enabled, Func<Dispatcher, CancellationToken, Task> warmup) {
            var clock = System.Diagnostics.Stopwatch.StartNew();
            var stages = new List<string>();
            var status = enabled ? ViewerWarmupStatus.Completed : ViewerWarmupStatus.Disabled;
            string error = null;
            try {
                if (enabled) {
                    var dispatcher = await ready.Task.ConfigureAwait(false);
                    var token = warmupCancellation.Token;
                    token.ThrowIfCancellationRequested();
                    if (warmup == null) {
                        await ViewerWarmup.RunAsync(dispatcher, token, stages.Add).ConfigureAwait(false);
                    }
                    else {
                        await warmup(dispatcher, token).ConfigureAwait(false);
                    }
                    token.ThrowIfCancellationRequested();
                }
            }
            catch (OperationCanceledException) when (warmupCancellation.IsCancellationRequested) { status = ViewerWarmupStatus.Canceled; }
            catch (Exception ex) { status = ViewerWarmupStatus.Failed; error = ex.GetType().Name; }
            finally { warmupCancellation.Dispose(); }
            return new ViewerWarmupResult(status, clock.Elapsed.TotalMilliseconds, error, stages.ToArray());
        }

        private void CancelWarmup() {
            if (Warmup?.IsCompleted == true) {
                return;
            }
            try {
                warmupCancellation.Cancel();
            }
            catch (ObjectDisposedException) { }
        }

        internal void Attach(ViewerSession session) {
            lock (gate) {
                if (stopping) {
                    throw new OperationCanceledException("Preview runtime is stopping.");
                }
                sessions.Add(session);
            }
            CancelWarmup();
        }

        internal void Release(ViewerSession session) {
            lock (gate) {
                sessions.Remove(session);
            }
        }

        private void UnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e) {
            e.Handled = true;
            Stop(e.Exception);
        }

        public void Dispose() => Stop(null);

        private async void Stop(Exception failure) {
            ViewerSession[] remaining;
            lock (gate) {
                if (stopping) {
                    return;
                }
                stopping = true;
                remaining = sessions.ToArray();
            }
            CancelWarmup();
            try {
                var dispatcher = await ready.Task.ConfigureAwait(false);
                await dispatcher.InvokeAsync(() => {
                    foreach (var session in remaining) {
                        session.StopFromRuntime(failure);
                    }
                }).Task.ConfigureAwait(false);
                await Task.WhenAll(remaining.Select(session => session.Stopped)).ConfigureAwait(false);
                await Warmup.ConfigureAwait(false);
                dispatcher.BeginInvokeShutdown(DispatcherPriority.Background);
            }
            catch (Exception ex) {
                // A failed/dead dispatcher cannot run more UI cleanup. All waiters
                // must still complete; the Word callbacks contain no UI references.
                foreach (var session in remaining) {
                    session.DispatcherLost(failure ?? ex);
                }
            }
        }
    }
}