using System;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Threading;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    internal enum LocateCancelReason {
        None, UserInput, WindowChanged, SourceUnavailable, ControllerStopped
    }

    // Scalar result only: retaining diagnostics must not retain Word COM references.
    internal sealed class LocateResult {
        internal string Outcome {
            get;
        }
        internal LocateCancelReason CancelReason {
            get;
        }
        internal LocateResult(string outcome, LocateCancelReason cancelReason) {
            Outcome = outcome;
            CancelReason = cancelReason;
        }
    }

    // Bounded native scrolling only. No XML, UIA, hidden destination measurement,
    // or scroll-position polling, and no Word calls off its owning STA.
    internal sealed class LocateScroll : IDisposable {
        private readonly WordInterop.Window window;
        private readonly LocateAnchor anchor;
        private readonly LocateStepCache cache;
        private readonly CancellationTokenSource cancellation = new CancellationTokenSource();
        private readonly Action<string> diagnostic;
        private readonly IntPtr handle;
        private readonly long requestedAt, exportsAtRequest;
        private double pixelsPerLine = 16;
        private bool disposed, slow;
        private Rect viewport;
        internal Task Completion { get; private set; } = Task.CompletedTask;
        internal Action<double, double> Frame;
        internal double MinimumScrollPixels => pixelsPerLine;
        internal int NativeGotoCalls {
            get; private set;
        }
        internal int ScrollCalls {
            get; private set;
        }
        internal int CorrectionCalls {
            get; private set;
        }
        internal int CalibrationCalls {
            get; private set;
        }
        internal int AnimationFrames {
            get; private set;
        }
        internal int TotalLines {
            get; private set;
        }
        internal double MaxScrollMs {
            get; private set;
        }
        internal double NativeGotoMs {
            get; private set;
        }
        internal double ElapsedMs {
            get; private set;
        }
        internal long XmlExports => PictureSource.ExportCount - exportsAtRequest;
        internal bool Degraded => slow;
        internal string Outcome { get; private set; } = "Pending";
        internal LocateCancelReason CancelReason {
            get; private set;
        }
        internal LocateResult Result {
            get; private set;
        }
        internal double LastCenterError {
            get; private set;
        }

        internal LocateScroll(WordInterop.Window window, LocateAnchor anchor, LocateStepCache cache, Action<string> diagnostic, long requestedAt = 0) {
            this.window = window;
            this.anchor = anchor ?? throw new ArgumentNullException(nameof(anchor));
            this.cache = cache;
            this.diagnostic = diagnostic;
            handle = new IntPtr(window.Hwnd);
            this.requestedAt = requestedAt == 0 ? Stopwatch.GetTimestamp() : requestedAt;
            exportsAtRequest = PictureSource.ExportCount;
        }
        internal static double MillisecondsSince(long timestamp) => (Stopwatch.GetTimestamp() - timestamp) * 1000.0 / Stopwatch.Frequency;
        internal static double Ease(double t) => 1 - Math.Pow(1 - Math.Max(0, Math.Min(1, t)), 3);
        internal static double Duration(double distance, double height) => Math.Max(250, Math.Min(450, 250 + 200 * Math.Abs(distance) / Math.Max(1, height)));

        private bool TryBounds(out Rect bounds) {
            try {
                bounds = anchor.Bounds(window);
                return true;
            }
            catch (System.Runtime.InteropServices.COMException) { bounds = Rect.Empty; return false; }
        }
        private double Error(Rect bounds) => bounds.Top + bounds.Height / 2 - viewport.Top - viewport.Height / 2;
        private void Lines(int count) {
            if (count == 0) {
                return;
            }
            cancellation.Token.ThrowIfCancellationRequested();
            long started = Stopwatch.GetTimestamp();
            window.SmallScroll(Down: count);
            double elapsed = MillisecondsSince(started);
            ScrollCalls++;
            TotalLines += Math.Abs(count);
            MaxScrollMs = Math.Max(MaxScrollMs, elapsed);
            slow |= elapsed > 50;
        }
        private async Task Yield() {
            await Dispatcher.Yield(DispatcherPriority.Background);
            cancellation.Token.ThrowIfCancellationRequested();
        }
        internal void Start(bool animate, Func<bool> active, Func<LocateCancelReason> inactiveReason = null) =>
            Completion = RunAsync(animate, active, inactiveReason);

        private async Task RunAsync(bool animate, Func<bool> active, Func<LocateCancelReason> inactiveReason) {
            bool Active() {
                if (active()) {
                    return true;
                }
                RecordReason(inactiveReason?.Invoke() ?? LocateCancelReason.SourceUnavailable);
                return false;
            }
            bool Alive() {
                if (anchor.IsAlive()) {
                    return true;
                }
                RecordReason(LocateCancelReason.SourceUnavailable);
                return false;
            }
            try {
                using (var input = new LocateInput(handle, () => Cancel(LocateCancelReason.UserInput))) {
                    cancellation.Token.ThrowIfCancellationRequested();
                    if (!Active() || !Alive()) {
                        Outcome = "Invalid";
                        return;
                    }
                    var area = SourceViewport.Viewport(window);
                    if (!area.HasValue) {
                        RecordReason(LocateCancelReason.SourceUnavailable);
                        Outcome = "Invalid";
                        return;
                    }
                    viewport = area.Value;
                    var key = cache.Key(window);
                    bool calibrated = cache.TryGet(key, out pixelsPerLine);
                    if (!calibrated) {
                        pixelsPerLine = Math.Max(1, 16 * key.Item3 / 100.0);
                    }
                    Rect bounds = Rect.Empty;
                    bool nearby = anchor.MayBeVisible(window, viewport) && TryBounds(out bounds) &&
                        Math.Abs(Error(bounds)) <= 2 * viewport.Height && bounds.IntersectsWith(viewport);
                    if (!nearby) {
                        long started = Stopwatch.GetTimestamp();
                        anchor.Show(window);
                        NativeGotoCalls++;
                        NativeGotoMs = MillisecondsSince(started);
                        slow |= NativeGotoMs > 50;
                        await Yield();
                        if (!Active() || !Alive() || !TryBounds(out bounds)) {
                            RecordReason(LocateCancelReason.SourceUnavailable);
                            Outcome = "Invalid";
                            return;
                        }
                    }
                    // At most one useful calibration step, even on a cold view:
                    // final centering still needs the correct zoom/DPI unit. A slow
                    // jump disables animation, not this bounded final-position work.
                    if (!calibrated && Math.Abs(Error(bounds)) > pixelsPerLine / 2) {
                        long started = Stopwatch.GetTimestamp();
                        double before = bounds.Top;
                        int direction = Math.Sign(Error(bounds));
                        Lines(direction); // The calibration step is already toward the target.
                        CalibrationCalls++;
                        await Yield();
                        if (!Active() || !TryBounds(out bounds)) {
                            RecordReason(LocateCancelReason.SourceUnavailable);
                            Outcome = "Canceled";
                            return;
                        }
                        double step = (before - bounds.Top) * direction;
                        if (step >= 1 && step <= viewport.Height / 4) {
                            pixelsPerLine = step;
                            cache.Set(key, step);
                        }
                        else {
                            slow = true;
                        }
                        slow |= MillisecondsSince(started) > 50;
                    }
                    double error = Error(bounds);
                    int total = (int)Math.Round(error / pixelsPerLine);
                    // After a native jump, animate at most one viewport. A nearby
                    // already measurable target may be up to two viewports away.
                    int limit = (int)Math.Ceiling(viewport.Height * (nearby ? 2 : 1) / pixelsPerLine);
                    total = Math.Max(-limit, Math.Min(limit, total));
                    if (animate && !slow && total != 0) {
                        var clock = Stopwatch.StartNew();
                        double duration = Duration(error, viewport.Height);
                        int applied = 0;
                        int perFrame = Math.Max(1, (int)Math.Ceiling(viewport.Height / (4 * pixelsPerLine)));
                        while (clock.Elapsed.TotalMilliseconds < duration) {
                            await Task.Delay(34, cancellation.Token);
                            if (!Active()) {
                                Outcome = "Canceled";
                                return;
                            }
                            double progress = Math.Min(1, clock.Elapsed.TotalMilliseconds / duration);
                            int wanted = (int)Math.Round(total * Ease(progress));
                            int delta = Math.Max(-perFrame, Math.Min(perFrame, wanted - applied));
                            if (delta == 0) {
                                continue;
                            }
                            Lines(delta);
                            applied += delta;
                            AnimationFrames++;
                            Frame?.Invoke(clock.Elapsed.TotalMilliseconds, applied * pixelsPerLine);
                            if (slow) {
                                break;
                            }
                        }
                    }
                    cancellation.Token.ThrowIfCancellationRequested();
                    if (!Active() || !Alive()) {
                        Outcome = "Canceled";
                        return;
                    }
                    // A short, synchronous guard only. Never keep repaint disabled
                    // across an await or spend multiple trips finding an endpoint.
                    bool updating = window.Application.ScreenUpdating;
                    window.Application.ScreenUpdating = false;
                    try {
                        anchor.Select();
                        for (int i = 0; i < 2; i++) {
                            if (!TryBounds(out bounds)) {
                                break;
                            }
                            LastCenterError = Error(bounds);
                            int lines = (int)Math.Round(LastCenterError / pixelsPerLine);
                            int maximum = Math.Max(1, (int)Math.Ceiling(viewport.Height / pixelsPerLine));
                            lines = Math.Max(-maximum, Math.Min(maximum, lines));
                            if (lines == 0) {
                                break;
                            }
                            Lines(lines);
                            CorrectionCalls++;
                        }
                    }
                    finally { window.Application.ScreenUpdating = updating; }
                    cancellation.Token.ThrowIfCancellationRequested();
                    Outcome = "Completed";
                }
            }
            catch (OperationCanceledException) { Outcome = "Canceled"; }
            catch (Exception ex) { Outcome = "Failed"; diagnostic("LocateFailed=" + ex.GetType().Name); }
            finally {
                Result = new LocateResult(Outcome, CancelReason);
                ElapsedMs = MillisecondsSince(requestedAt);
                diagnostic(string.Format(System.Globalization.CultureInfo.InvariantCulture,
                    "LocateCompleted Outcome={0} TotalMs={1:F1} GotoCalls={2} GotoMs={3:F1} ScrollCalls={4} MaxScrollMs={5:F1} Frames={6} Corrections={7} XmlExports={8} UiaCalls=0 Degraded={9} CancelReason={10}",
                    Outcome, ElapsedMs, NativeGotoCalls, NativeGotoMs, ScrollCalls, MaxScrollMs, AnimationFrames, CorrectionCalls, XmlExports, slow, CancelReason));
                Dispose();
            }
        }
        private void RecordReason(LocateCancelReason reason) {
            // The first interruption is the cause; later cleanup must not replace it.
            if (CancelReason == LocateCancelReason.None) {
                CancelReason = reason;
            }
        }
        internal void Cancel(LocateCancelReason reason = LocateCancelReason.ControllerStopped) {
            if (!disposed) {
                RecordReason(reason);
                cancellation.Cancel();
            }
        }
        public void Dispose() {
            if (disposed) {
                return;
            }
            disposed = true;
            cancellation.Dispose();
            anchor.Dispose();
        }
    }
}