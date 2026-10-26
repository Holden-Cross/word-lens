using System;
using System.Globalization;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using WordLens.Core;

namespace WordLens.Viewer {
    // The window never leaves its STA. This proxy is owned by the Word thread.
    internal sealed class ViewerSession {
        private readonly TaskCompletionSource<ViewerWindow> ready = new TaskCompletionSource<ViewerWindow>(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource<bool> stopped = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        private volatile bool closing;
        private int imageVersion;
        private readonly Func<Action, int, Task> onWord;
        private readonly Action<string> diagnostic;
        internal bool IsClosing => closing;
        internal Task Stopped => stopped.Task;
        internal Task Ready => ready.Task;

        internal ViewerSession(IntPtr owner, CultureInfo language, Rect? bounds,
            Func<Action, int, Task> onWord, Action<int> navigate, Action retry, Action save, Action copy,
            Func<CancellationToken, Rect?> target, Action beginClose, Action enableSource, Action ended,
            Action<string> diagnostic, Func<ViewerWindow> createWindow = null) {
            this.onWord = onWord;
            this.diagnostic = diagnostic;
            var thread = new Thread(() => {
                ViewerWindow window = null;
                try {
                    SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
                    window = createWindow != null ? createWindow() : new ViewerWindow(owner, language, bounds);
                    window.Dispatcher.UnhandledException += (s, e) => {
                        e.Handled = true;
                        Fail(e.Exception);
                    };
                    async void Command(Action action) {
                        try {
                            await onWord(action, imageVersion);
                        }
                        catch (OperationCanceledException) { }
                    }
                    window.NavigateRequested += direction => Command(() => navigate(direction));
                    window.RetryRequested += () => Command(retry);
                    window.SaveRequested += () => Command(save);
                    window.CopyRequested += () => Command(copy);
                    window.CloseTargetRequestedAsync = async token => {
                        Rect? result = null;
                        await onWord(() => { if (!token.IsCancellationRequested) { result = target(token); } }, -1);
                        return result;
                    };
                    window.ClosingStarted += () => { closing = true; CommandLifecycle(beginClose); };
                    window.BeforeFinalCloseAsync = () => onWord(enableSource, -1);
                    window.TransitionMeasured += message => CommandLifecycle(() => diagnostic(message));
                    window.Closed += async (s, e) => {
                        closing = true;
                        CommandLifecycle(ended);
                        await window.WaitForOperationsAsync();
                        window.Dispatcher.BeginInvokeShutdown(DispatcherPriority.Background);
                    };
                    async void CommandLifecycle(Action action) {
                        try {
                            await onWord(action, -1);
                        }
                        catch (OperationCanceledException) { }
                    }
                    window.Show();
                    ready.TrySetResult(window);
                    Dispatcher.Run();
                }
                catch (Exception ex) {
                    closing = true;
                    ready.TrySetException(ex);
                    // Startup and dispatcher failures share the controller's cleanup path.
                    CleanupFailure(ex);
                }
                finally {
                    if (window != null && !window.Dispatcher.HasShutdownFinished) {
                        window.BeforeFinalCloseAsync = null;
                        window.CloseImmediately();
                    }
                    stopped.TrySetResult(true);
                }
            }) {
                IsBackground = true,
                Name = "WordLens preview"
            };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();

            async void CleanupFailure(Exception ex) {
                try {
                    await onWord(() => { diagnostic("PreviewError=" + ex.GetType().Name); enableSource(); ended(); }, -1);
                }
                catch (OperationCanceledException) { }
            }
        }

        private async void Fail(Exception ex) {
            CloseImmediately();
            try {
                await onWord(() => diagnostic("PreviewError=" + ex.GetType().Name), -1);
            }
            catch (OperationCanceledException) { }
        }

        internal async Task<T> InvokeAsync<T>(Func<ViewerWindow, T> action) {
            var window = await ready.Task.ConfigureAwait(false);
            return await window.Dispatcher.InvokeAsync(() => action(window)).Task.ConfigureAwait(false);
        }
        internal Task InvokeAsync(Action<ViewerWindow> action) => InvokeAsync(w => { action(w); return true; });
        private async void Post(Action<ViewerWindow> action) {
            try {
                await InvokeAsync(w => { if (!w.IsClosing) { action(w); } });
            }
            catch (OperationCanceledException) { }
            catch (InvalidOperationException) when (closing) { }
            catch (Exception ex) { Fail(ex); }
        }
        internal void SetIndex(int index, int count, bool complete = true) => Post(w => w.SetIndex(index, count, complete));
        internal void SetLoading(int version) => Post(w => { imageVersion = version; w.SetLoading(); });
        internal Task<bool> SetImageAsync(BitmapSource bitmap, int version) {
            if (!bitmap.IsFrozen) {
                throw new ArgumentException("Cross-thread bitmaps must be frozen.", nameof(bitmap));
            }
            return InvokeAsync(w => {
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