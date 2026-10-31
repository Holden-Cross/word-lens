using System;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media.Imaging;
using WordLens.Core;

namespace WordLens.Viewer {
    // The window never leaves its STA. This proxy is owned by the Word thread.
    internal sealed class ViewerSession {
        private readonly TaskCompletionSource<bool> ready = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource<bool> stopped = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly ViewerRuntime runtime;
        private ViewerWindow window;
        private Action detach;
        private Action enableSource, ended;
        private int completionStarted, failureReported, endedNotified;
        private volatile bool closing;
        private int imageVersion;
        private Task posted = Task.CompletedTask;
        private Func<Action, int, Task> onWord;
        private Action<string> diagnostic;
        internal bool IsClosing => closing;
        internal Task Stopped => stopped.Task;
        internal Task Ready => ready.Task;

        internal ViewerSession(ViewerRuntime runtime, IntPtr owner, CultureInfo language, Rect? bounds,
            Func<Action, int, Task> onWord, Action<int> navigate, Action retry, Action save, Action copy,
            Func<CancellationToken, Rect?> target, Action beginClose, Action enableSource, Action ended,
            Action<string> diagnostic, Func<ViewerWindow> createWindow = null, Action<int, long> locate = null, Action stopWork = null,
            Func<string, string> startupMeasured = null) {
            this.onWord = onWord;
            this.diagnostic = diagnostic;
            this.runtime = runtime;
            this.enableSource = enableSource;
            this.ended = ended;
            Initialize();

            async void Initialize() {
                try {
                    runtime.Attach(this);
                    var dispatcher = await runtime.Ready.ConfigureAwait(false);
                    await dispatcher.InvokeAsync(Create).Task.ConfigureAwait(false);
                }
                catch (Exception ex) {
                    closing = true;
                    ready.TrySetException(ex);
                    ReportFailure(ex);
                    if (window == null) {
                        Complete();
                    }
                    else {
                        CloseImmediately();
                    }
                }
            }
            void Create() {
                // Incoming dispatch/native callbacks can temporarily change the
                // thread context. The actual preview HWND must always be PMv2.
                using (var dpi = new ViewerDpi()) {
                    CreateInDpiContext();
                }
            }
            void CreateInDpiContext() {
                if (runtime.IsStopping) {
                    throw new OperationCanceledException("Preview runtime is stopping.");
                }
                try {
                    MeasureStartup("RuntimeReady");
                    window = createWindow != null ? createWindow() : new ViewerWindow(owner, language, bounds);
                    MeasureStartup("WindowConstructed");
                    async void Command(Action action) {
                        try {
                            await onWord(action, imageVersion);
                        }
                        catch (OperationCanceledException) { }
                        catch (Exception ex) { Fail(ex); }
                    }
                    window.NavigateRequested += direction => Command(() => navigate(direction));
                    window.RetryRequested += () => Command(retry);
                    window.SaveRequested += () => Command(save);
                    window.CopyRequested += () => Command(copy);
                    bool workStopped = false;
                    void StopWork() {
                        if (!workStopped) {
                            workStopped = true;
                            stopWork?.Invoke();
                        }
                    }
                    long locateClicked = 0;
                    window.LocateRequested += () => {
                        locateClicked = System.Diagnostics.Stopwatch.GetTimestamp();
                        int requestedVersion = imageVersion;
                        // Only token cancellation crosses threads. It does not call Word.
                        StopWork();
                        CommandLifecycle(() => locate?.Invoke(requestedVersion, locateClicked));
                        window.CompleteLocate(true);
                    };
                    window.CloseTargetRequestedAsync = async token => {
                        Rect? result = null;
                        await onWord(() => { if (!token.IsCancellationRequested) { result = target(token); } }, -1);
                        return result;
                    };
                    window.ClosingStarted += () => {
                        closing = true;
                        StopWork();
                        double elapsed = locateClicked == 0 ? 0 : (System.Diagnostics.Stopwatch.GetTimestamp() - locateClicked) * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
                        CommandLifecycle(() => {
                            beginClose();
                            if (locateClicked != 0) {
                                diagnostic("LocateCloseStarted Ms=" + elapsed.ToString("F1", CultureInfo.InvariantCulture));
                            }
                        });
                    };
                    window.BeforeFinalCloseAsync = () => onWord(enableSource, -1);
                    window.TransitionMeasured += message => CommandLifecycle(() => diagnostic(message));
                    EventHandler closed = async (s, e) => {
                        closing = true;
                        if (locateClicked != 0) {
                            double elapsed = (System.Diagnostics.Stopwatch.GetTimestamp() - locateClicked) * 1000.0 / System.Diagnostics.Stopwatch.Frequency;
                            CommandLifecycle(() => diagnostic("LocatePreviewClosed Ms=" + elapsed.ToString("F1", CultureInfo.InvariantCulture)));
                        }
                        NotifyEnded();
                        await CompleteAsync();
                    };
                    async void CommandLifecycle(Action action) {
                        try {
                            await onWord(action, -1);
                        }
                        catch (OperationCanceledException) { }
                        catch (Exception ex) { Fail(ex); }
                    }
                    void MeasureStartup(string stage) {
#if DEBUG
                        if (startupMeasured == null) {
                            return;
                        }
                        string message = startupMeasured(stage);
                        CommandLifecycle(() => diagnostic(message));
#endif
                    }
                    EventHandler rendered = (s, e) => MeasureStartup("WindowRendered");
#if DEBUG
                    window.ContentRendered += rendered;
                    window.FirstImageRendered += () => MeasureStartup("ImageRendered");
#endif
                    window.Closed += closed;
                    detach = () => {
                        window.Closed -= closed;
                        window.ContentRendered -= rendered;
                        window.ReleaseSessionCallbacks();
                    };
                    if (runtime.IsStopping) {
                        closing = true;
                    }
                    if (closing) {
                        window.BeforeFinalCloseAsync = null;
                        window.CloseImmediately();
                    }
                    else {
                        using (var dpi = new ViewerDpi()) {
                            window.Show();
                        }
                        MeasureStartup("ShowReturned");
                    }
                    ready.TrySetResult(true);
                }
                catch (Exception ex) {
                    closing = true;
                    ready.TrySetException(ex);
                    ReportFailure(ex);
                    if (window != null) {
                        window.BeforeFinalCloseAsync = null;
                        window.CloseImmediately();
                    }
                    _ = CompleteAsync();
                }
            }
        }

        private async Task CompleteAsync() {
            if (Interlocked.Exchange(ref completionStarted, 1) != 0) {
                return;
            }
            try {
                if (window != null) {
                    await window.WaitForOperationsAsync();
                }
            }
            finally {
                try {
                    detach?.Invoke();
                }
                finally {
                    detach = null;
                    window = null;
                    Complete();
                }
            }
        }

        private void Complete() {
            enableSource = null;
            ended = null;
            onWord = null;
            diagnostic = null;
            stopped.TrySetResult(true);
            runtime.Release(this);
        }

        private async void ReportFailure(Exception ex) {
            if (Interlocked.Exchange(ref failureReported, 1) != 0) {
                return;
            }
            var enable = enableSource;
            var end = Interlocked.Exchange(ref endedNotified, 1) == 0 ? ended : null;
            var schedule = onWord;
            var log = diagnostic;
            try {
                if (schedule != null) {
                    await schedule(() => { log?.Invoke("PreviewError=" + ex.GetType().Name); enable?.Invoke(); end?.Invoke(); }, -1);
                }
            }
            catch (Exception) { /* Word may already have stopped dispatching. */ }
        }

        private async void NotifyEnded() {
            if (Interlocked.Exchange(ref endedNotified, 1) != 0) {
                return;
            }
            var end = ended;
            var schedule = onWord;
            try {
                if (schedule != null) {
                    await schedule(() => end?.Invoke(), -1);
                }
            }
            catch (Exception) { /* Word shutdown must not hold the preview runtime. */ }
        }

        internal void StopFromRuntime(Exception failure) {
            closing = true;
            if (failure != null) {
                ReportFailure(failure);
            }
            if (window != null) {
                window.BeforeFinalCloseAsync = null;
                window.CloseImmediately();
            }
        }

        internal void DispatcherLost(Exception failure) {
            closing = true;
            ready.TrySetException(failure);
            ReportFailure(failure);
            if (window != null && window.Dispatcher.CheckAccess()) {
                try {
                    window.BeforeFinalCloseAsync = null;
                    window.CloseImmediately();
                    detach?.Invoke();
                }
                catch (Exception) { }
            }
            detach = null;
            window = null;
            Complete();
        }

        private void Fail(Exception ex) {
            ReportFailure(ex);
            CloseImmediately();
        }

        internal async Task<T> InvokeAsync<T>(Func<ViewerWindow, T> action) {
            await ready.Task.ConfigureAwait(false);
            var dispatcher = await runtime.Ready.ConfigureAwait(false);
            return await dispatcher.InvokeAsync(() => {
                if (window == null) {
                    throw new OperationCanceledException("Preview session has stopped.");
                }
                return action(window);
            }).Task.ConfigureAwait(false);
        }
        internal Task InvokeAsync(Action<ViewerWindow> action) => InvokeAsync(w => { action(w); return true; });
        private void Post(Action<ViewerWindow> action) {
            posted = PostAsync(posted, action);
        }
        private async Task PostAsync(Task previous, Action<ViewerWindow> action) {
            try {
                await previous.ConfigureAwait(false);
                await InvokeAsync(w => { if (!w.IsClosing) { action(w); } });
            }
            catch (OperationCanceledException) { }
            catch (InvalidOperationException) when (closing) { }
            catch (Exception ex) { Fail(ex); }
        }
        internal void SetIndex(int index, int count, bool complete = true) => Post(w => w.SetIndex(index, count, complete));
        internal void SetLoading(int version) => Post(w => { imageVersion = version; w.SetLoading(); });
        internal async Task<bool> SetImageAsync(BitmapSource bitmap, int version) {
            if (!bitmap.IsFrozen) {
                throw new ArgumentException("Cross-thread bitmaps must be frozen.", nameof(bitmap));
            }
            // SetLoading may have been queued before Ready. Preserve its order even
            // when a small image finishes decoding before window construction.
            await posted.ConfigureAwait(false);
            if (closing) {
                return false;
            }
            return await InvokeAsync(w => {
                if (w.IsClosing || imageVersion != version) {
                    return false;
                }
                w.SetImage(bitmap);
                return true;
            });
        }
        internal void SetError(string code) => Post(w => w.SetError(code));
        internal void RefreshPointer() => Post(w => w.RefreshPointer());
        internal void CopySnapshot(ImageSnapshot snapshot) => Post(w => w.CopySnapshot(snapshot));
        internal void SaveSnapshot(ImageSnapshot snapshot, string name, bool untitled, int number) => Post(w => w.SaveSnapshot(snapshot, name, untitled, number));
        internal async Task WaitForPresentationAsync(CancellationToken token) {
            token.ThrowIfCancellationRequested();
            var wait = await InvokeAsync(w => w.WaitForPresentationAsync(token));
            await wait.ConfigureAwait(false);
        }
        internal async void CloseImmediately() {
            closing = true;
            try {
                await InvokeAsync(w => w.CloseImmediately());
            }
            catch (OperationCanceledException) { }
            catch (InvalidOperationException) { }
            catch (Exception) when (ready.Task.IsFaulted) { }
        }
    }
}