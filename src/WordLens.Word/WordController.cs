using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Media.Imaging;
using WordLens.Core;
using WordLens.Viewer;
using Office = Microsoft.Office.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    public sealed class WordController : IDisposable {
        // Run before instance fields touch WPF on Word's original thread.
        static WordController() {
            ViewerDpi.Configure();
        }

        private readonly WordInterop.Application application;
        private readonly Control dispatcher = new Control();
        private readonly System.Windows.Forms.Timer lifetime = new System.Windows.Forms.Timer { Interval = 250 };
        private ViewerSession viewer;
        private ViewerRuntime viewerRuntime;
        private readonly bool warmupEnabled;
        private readonly System.Windows.Threading.Dispatcher wordDispatcher = System.Windows.Threading.Dispatcher.CurrentDispatcher;
        private CancellationTokenSource cancellation;
        private WordInterop.Window source;
        private WordInterop.Document document;
        private WordInterop.Range selection;
        private WordInterop.Shape selectedShape;
        private IntPtr hwnd;
        private IntPtr sourceFocus;
        private int horizontal;
        private bool pending, disposed, sourceDisabled, exiting;
        private Guid session;
        private readonly List<PictureIndexEntry> pictures = new List<PictureIndexEntry>();
        private readonly Dictionary<PictureIndexEntry, CachedImage> cache = new Dictionary<PictureIndexEntry, CachedImage>();
        private readonly SemaphoreSlim decodeGate = new SemaphoreSlim(1, 1);
        internal Func<ImageSnapshot, CancellationToken, BitmapSource> ImageDecoder = ImagePipeline.Decode;
        internal Func<ViewerWindow> WindowFactory;
        private CancellationTokenSource imageCancellation;
        private ImageSnapshot currentSnapshot;
        private WordInterop.Range initialRange;
        private string initialDrawingId;
        private bool initialInline;
        private System.Windows.Rect? initialBounds;
        private PictureIndexEntry shownPicture;
        private LocateAnchor shownLocateAnchor;
        private LocateScroll pendingLocate, activeLocate;
        private readonly LocateStepCache locateSteps = new LocateStepCache();
        private Task locateCompletion = Task.CompletedTask;
        private LocateResult lastLocateResult;
        private int currentIndex = -1, requestVersion;
        private PictureIndexBuilder indexBuilder;
        private PictureIndexEntry currentPicture;
        private bool indexReady;
        private readonly Dictionary<WordInterop.Document, DocumentIndexCache> documentIndexes = new Dictionary<WordInterop.Document, DocumentIndexCache>();
        private sealed class CachedImage {
            public string Hash; public BitmapSource Bitmap;
        }
        public WordController(WordInterop.Application application) : this(application, true) { }

        internal WordController(WordInterop.Application application, bool warmupEnabled) {
            this.application = application;
            this.warmupEnabled = warmupEnabled;
            viewerRuntime = new ViewerRuntime(warmupEnabled);
            ObserveRuntimeReady(viewerRuntime);
            ExportRecovery.StartCleanup();
            var handle = dispatcher.Handle;
            application.WindowBeforeDoubleClick += BeforeDoubleClick;
            application.DocumentBeforeClose += DocumentBeforeClose;
            application.WindowActivate += WindowActivate;
            ((WordInterop.ApplicationEvents4_Event)application).Quit += Quit;
            lifetime.Tick += (s, e) => CheckSource();
            DiagnosticLog.Write("ControllerStarted");
        }
        private async void ObserveRuntimeReady(ViewerRuntime runtime) {
            try {
                await runtime.Ready.ConfigureAwait(false);
                await wordDispatcher.InvokeAsync(() => DiagnosticLog.Write("PreviewRuntimeReadyMs=" +
                    runtime.StartupMilliseconds.ToString("F1", CultureInfo.InvariantCulture))).Task.ConfigureAwait(false);
                var result = await runtime.Warmup.ConfigureAwait(false);
                await wordDispatcher.InvokeAsync(() => {
                    DiagnosticLog.Write("PreviewWarmup Status=" + result.Status + " Ms=" + result.Milliseconds.ToString("F1", CultureInfo.InvariantCulture) +
                        " Error=" + (result.ErrorType ?? "None"));
                    foreach (string stage in result.Stages) {
                        DiagnosticLog.Write("PreviewWarmupStage " + stage);
                    }
                }).Task.ConfigureAwait(false);
            }
            catch (Exception) { /* A failed prewarm is retired and replaced on the next request. */ }
        }
        private void BeforeDoubleClick(WordInterop.Selection selected, ref bool cancel) {
            wordDispatcher.VerifyAccess();
            activeLocate?.Cancel(LocateCancelReason.UserInput);
            var preflightClock = System.Diagnostics.Stopwatch.StartNew();
            if (disposed) {
                return;
            }

            DiagnosticLog.Write("DoubleClick");
            if (pending || viewer != null) {
                return;
            }

            try {
                var window = application.ActiveWindow;
                var doc = window.Document;
                DiagnosticLog.Write("Format=" + doc.SaveFormat + " Protection=" + (int)doc.ProtectionType);
                if (doc.SaveFormat != (int)WordInterop.WdSaveFormat.wdFormatXMLDocument &&
                    doc.SaveFormat != (int)WordInterop.WdSaveFormat.wdFormatDocumentDefault) {
                    return;
                }

                if (doc.ProtectionType != WordInterop.WdProtectionType.wdNoProtection) {
                    return;
                }

                PictureHit resolved;
                // Do not let Office's incoming System-aware callback virtualize the
                // cursor differently from this Word window's GetPoint/RangeFromPoint.
                // Restore before preflight, posting work, or opening any viewer UI.
                using (var dpi = new WindowDpiContext(new IntPtr(window.Hwnd))) {
                    DiagnosticLog.Write("HitDpi Thread=" + dpi.PreviousContext.ToInt64().ToString("X") +
                        " Window=" + dpi.WindowContext.ToInt64().ToString("X") +
                        " Dpi=" + GetDpiForWindow(new IntPtr(window.Hwnd)));
                    if (!GetCursorPos(out Point point)) {
                        DiagnosticLog.Write("HitRejected=CursorUnavailable");
                        return;
                    }
                    DiagnosticLog.Write("HitCursor=" + point.X + "," + point.Y);
                    object hit = window.RangeFromPoint(point.X, point.Y);
                    resolved = PictureHitResolver.Resolve(window, selected, hit, point.X, point.Y);
                }
                if (resolved == null) {
                    return;
                }

                WordInterop.Range range = resolved.Range;
                string drawingId = resolved.DrawingId;
                bool inline = resolved.Inline;
                // Format and rectangular geometry cannot be inferred from wdInlineShapePicture.
                // Preflight before Cancel so SVG/masks keep Word's native double-click action.
                Guid newSession = Guid.NewGuid();
                var instance = drawingId ?? range.Start.ToString(CultureInfo.InvariantCulture);
                ImageSnapshot snapshot = null;
                PictureSource capturedSource = null;
                string loadError = null;
                try {
                    capturedSource = PictureSource.Capture(range, inline, drawingId);
                    snapshot = capturedSource.Read(newSession, instance, inline, metadataOnly: true);
                }
                catch (ImageReadException ex) {
                    DiagnosticLog.Write("Preflight=" + ex.Code);
                    if (ex.Code == "UnsupportedImage" || ex.Code == "UnsupportedCrop" || ex.Code == "AmbiguousInstance") {
                        return;
                    }

                    loadError = ex.Code;
                }
                source = window;
                document = doc;
                hwnd = new IntPtr(window.Hwnd);
                selection = selected.Range.Duplicate;
                selectedShape = inline ? null : selected.ShapeRange[1];
                sourceFocus = GetFocus();
                horizontal = window.HorizontalPercentScrolled;
                session = newSession;
                pending = true;
                initialRange = range.Duplicate;
                initialDrawingId = drawingId;
                initialInline = inline;
                initialBounds = snapshot != null && snapshot.CanAnimateFromWord ? resolved.ScreenBounds : null;
                cancel = true;
                DiagnosticLog.Write("Accepted");
                DiagnosticLog.Write("PreflightMs=" + preflightClock.ElapsedMilliseconds);
                DiagnosticLog.Write("Startup Session=" + newSession + " Stage=Preflight Ms=" + preflightClock.Elapsed.TotalMilliseconds.ToString("F1", CultureInfo.InvariantCulture));
                dispatcher.BeginInvoke(new Action(() => OpenCore(newSession, null, loadError, capturedSource, preflightClock)));
            }
            catch (Exception ex) {
                Diagnose(ex);
                if (!pending) {
                    ResetReferences();
                }
            }
        }
        private void Open(Guid requestSession, ImageSnapshot snapshot, string loadError) => OpenCore(requestSession, snapshot, loadError);

        private async void OpenCore(Guid requestSession, ImageSnapshot snapshot, string loadError,
            PictureSource capturedSource = null, System.Diagnostics.Stopwatch openingClock = null) {
            if (disposed || !pending || source == null || session != requestSession) {
                return;
            }

            try {
                openingClock = openingClock ?? System.Diagnostics.Stopwatch.StartNew();
                cancellation = new CancellationTokenSource();
                // Startup now yields to another STA. Protect the captured source before
                // yielding, including the interval before the preview HWND exists.
                if (IsWindowEnabled(hwnd)) {
                    EnableWindow(hwnd, false);
                    sourceDisabled = true;
                }
                var workCancellation = cancellation;
                if (viewerRuntime.IsStopping) {
                    await viewerRuntime.Stopped;
                    if (disposed || session != requestSession) {
                        return;
                    }
                    viewerRuntime = new ViewerRuntime(warmupEnabled);
                    ObserveRuntimeReady(viewerRuntime);
                }
                viewer = new ViewerSession(viewerRuntime, hwnd, Language(), initialBounds,
                    (action, version) => OnWord(requestSession, version, action), Navigate, Retry, Save, Copy,
                    token => currentSnapshot != null && currentSnapshot.CanAnimateFromWord && shownPicture != null
                        ? shownPicture.TryGetScreenBounds(source) : null,
                    BeginClosing, EnableSource, EndSession, message => DiagnosticLog.Write(message), createWindow: WindowFactory, locate: SubmitLocate,
                    stopWork: () => { try { workCancellation.Cancel(); } catch (ObjectDisposedException) { } },
                    startupMeasured: stage => "Startup Session=" + requestSession + " Stage=" + stage + " Ms=" +
                        (openingClock?.Elapsed.TotalMilliseconds ?? 0).ToString("F1", CultureInfo.InvariantCulture));
                // Preflight already validated this instance; no extra XML export is needed.
                currentPicture = new PictureIndexEntry {
                    Range = initialRange.Duplicate,
                    Inline = initialInline,
                    DrawingId = initialDrawingId,
                    Position = initialRange.Start,
                    Order = int.MaxValue
                };
                if (!initialInline) {
                    currentPicture.Range.Expand(WordInterop.WdUnits.wdParagraph);
                    currentPicture.Position = currentPicture.Range.Start;
                }
                pictures.Add(currentPicture);
                currentIndex = 0;
                indexReady = false;
                var startingViewer = viewer;
                // Load posts to the ready window asynchronously; decoding need not wait for WPF startup.
                var firstImageClock = System.Diagnostics.Stopwatch.StartNew();
                var firstLoad = LoadCore(snapshot, loadError, capturedSource);
                capturedSource = null; // Do not retain the XML tree through deferred indexing.
                await startingViewer.Ready;
                wordDispatcher.VerifyAccess();
                if (session != requestSession || viewer != startingViewer || startingViewer.IsClosing) {
                    return;
                }
                viewer.SetIndex(0, 1, false);
                pending = false;
                lifetime.Start();
                DiagnosticLog.Write("ViewerOpened Session=" + requestSession);
                await firstLoad;
                if (session != requestSession || viewer == null || viewer.IsClosing) {
                    return;
                }

                var openingViewer = viewer;
                DiagnosticLog.Write("FirstImageReadyMs=" + firstImageClock.ElapsedMilliseconds);
                DiagnosticLog.Write("EntranceWaiting Session=" + requestSession);
                await openingViewer.WaitForPresentationAsync(cancellation.Token);
                if (session != requestSession || viewer != openingViewer || openingViewer.IsClosing) {
                    return;
                }

                viewer.RefreshPointer();
                DiagnosticLog.Write("EntranceSettled Session=" + requestSession + " FirstImagePresentedMs=" + firstImageClock.ElapsedMilliseconds);
                DiagnosticLog.Write("Startup Session=" + requestSession + " Stage=EntranceSettled Ms=" +
                    (openingClock?.Elapsed.TotalMilliseconds ?? firstImageClock.Elapsed.TotalMilliseconds).ToString("F1", CultureInfo.InvariantCulture));
                await BuildIndex(requestSession);
                if (session == requestSession && viewer == openingViewer && !openingViewer.IsClosing) {
                    Prefetch(requestSession, requestVersion);
                }
            }
            catch (OperationCanceledException) { }
            catch (Exception ex) {
                Diagnose(ex);
                if (session == requestSession && viewer != null && !viewer.Ready.IsFaulted) {
                    viewer.SetError((ex as ImageReadException)?.Code);
                }
                else if (session == requestSession) {
                    EndSession();
                }
            }
        }
        private async Task BuildIndex(Guid activeSession) {
            wordDispatcher.VerifyAccess();
            DiagnosticLog.Write("IndexStarting Session=" + activeSession);
            var activeViewer = viewer;
            var activeDocument = document;
            var token = cancellation.Token;
            indexBuilder = null;
            bool Active() => !disposed && !token.IsCancellationRequested && session == activeSession && viewer == activeViewer && !activeViewer.IsClosing;
            string path = DocumentIndexCache.SavedPath(activeDocument);
            string fingerprint = null;
            var validation = System.Diagnostics.Stopwatch.StartNew();
            if (path != null) {
                fingerprint = await DocumentIndexCache.HashFile(path, token);
                if (!Active()) {
                    return;
                }
                if (!string.Equals(path, DocumentIndexCache.SavedPath(activeDocument), StringComparison.OrdinalIgnoreCase)) {
                    path = null;
                    fingerprint = null;
                }
            }
            DiagnosticLog.Write("IndexCacheValidationMs=" + validation.ElapsedMilliseconds);
            PictureIndexBuilder.Progress resume = null;
            if (path != null && fingerprint != null && documentIndexes.TryGetValue(activeDocument, out var cached) &&
                string.Equals(cached.Path, path, StringComparison.OrdinalIgnoreCase) && cached.Fingerprint == fingerprint) {
                List<PictureIndexEntry> restored = null;
                try {
                    if (cached.Pending != null) {
                        WordInterop.InlineShapes inlines = null;
                        WordInterop.Shapes shapes = null;
                        try {
                            inlines = activeDocument.InlineShapes;
                            shapes = activeDocument.Shapes;
                            if (inlines.Count != cached.Pending.InlineCount || shapes.Count != cached.Pending.ShapeCount) {
                                throw new ImageReadException("InstanceInvalid");
                            }
                        }
                        finally {
                            if (inlines != null && Marshal.IsComObject(inlines)) {
                                Marshal.ReleaseComObject(inlines);
                            }
                            if (shapes != null && Marshal.IsComObject(shapes)) {
                                Marshal.ReleaseComObject(shapes);
                            }
                        }
                    }
                    restored = cached.Restore(activeDocument, currentPicture, token);
                }
                catch (OperationCanceledException) { throw; }
                catch (Exception ex) { Diagnose(ex); DiagnosticLog.Write("IndexCacheMiss=RestoreFailed"); }
                if (restored != null) {
                    MergeIndex(activeSession, activeViewer, restored);
                    if (cached.Pending == null) {
                        indexReady = true;
                        activeViewer.SetIndex(currentIndex, pictures.Count);
                        DiagnosticLog.Write("IndexCacheHit");
                        return;
                    }
                    resume = cached.Pending;
                    DiagnosticLog.Write("IndexCacheResume NextInline=" + resume.NextInline + " FloatingDone=" + resume.CompletedFloating.Count);
                }
            }
            else {
                DiagnosticLog.Write("IndexCacheMiss=" + (path == null ? "NotSaved" : fingerprint == null ? "FileUnavailable" :
                    documentIndexes.ContainsKey(activeDocument) ? "VersionChanged" : "Empty"));
            }
            if (resume == null) {
                documentIndexes.Remove(activeDocument);
            }
            var builder = new PictureIndexBuilder();
            indexBuilder = builder;
            await builder.Build(application, activeDocument, wordDispatcher, token,
                () => { if (session == activeSession && viewer == activeViewer) { activeViewer.RefreshPointer(); } },
                entries => MergeIndex(activeSession, activeViewer, entries), resume,
                path == null || fingerprint == null ? (Action<PictureIndexBuilder.Progress>)null : progress => {
                    if (!Active()) {
                        return;
                    }
                    if (!string.Equals(path, DocumentIndexCache.SavedPath(activeDocument), StringComparison.OrdinalIgnoreCase)) {
                        documentIndexes.Remove(activeDocument);
                        return;
                    }
                    documentIndexes[activeDocument] = new DocumentIndexCache {
                        Path = path,
                        Fingerprint = fingerprint,
                        Items = progress.Items.ToArray(),
                        Pending = progress
                    };
                    DiagnosticLog.Write("IndexCheckpointStored NextInline=" + progress.NextInline + " FloatingDone=" + progress.CompletedFloating.Count);
                });
            if (!Active()) {
                return;
            }
            indexReady = true;
            viewer.SetIndex(currentIndex, pictures.Count);
            if (path == null || fingerprint == null ||
                !string.Equals(path, DocumentIndexCache.SavedPath(activeDocument), StringComparison.OrdinalIgnoreCase)) {
                documentIndexes.Remove(activeDocument);
                return;
            }
            // Capture on the UI thread before hashing; do not retain session COM objects across the await.
            DocumentIndexCache candidate;
            try {
                candidate = DocumentIndexCache.Capture(path, fingerprint, pictures);
            }
            catch (Exception ex) { Diagnose(ex); DiagnosticLog.Write("IndexCacheNotStored=CaptureFailed"); return; }
            string after = await DocumentIndexCache.HashFile(path, token);
            if (!Active()) {
                return;
            }
            if (after == fingerprint && string.Equals(path, DocumentIndexCache.SavedPath(activeDocument), StringComparison.OrdinalIgnoreCase)) {
                documentIndexes[activeDocument] = candidate;
                DiagnosticLog.Write("IndexCacheStored");
            }
            else {
                documentIndexes.Remove(activeDocument);
                DiagnosticLog.Write("IndexCacheNotStored=VersionChanged");
            }
        }
        private void MergeIndex(Guid activeSession, ViewerSession activeViewer, IReadOnlyList<PictureIndexEntry> entries) {
            wordDispatcher.VerifyAccess();
            if (session != activeSession || viewer != activeViewer || activeViewer.IsClosing) {
                foreach (var entry in entries) {
                    entry.Dispose();
                }
                return;
            }
            int consumed = 0;
            try {
                for (; consumed < entries.Count; consumed++) {
                    var entry = entries[consumed];
                    var existing = pictures.FirstOrDefault(p => p.Inline == entry.Inline &&
                        (p.Inline ? p.Position == entry.Position : p.DrawingId == entry.DrawingId));
                    if (existing == null) {
                        pictures.Add(entry);
                    }
                    else {
                        existing.Position = entry.Position;
                        existing.Order = entry.Order;
                        existing.DrawingId = entry.DrawingId;
                        entry.Dispose();
                    }
                }
            }
            finally {
                // A failed merge must not leave unconsumed tracking ranges orphaned.
                for (; consumed < entries.Count; consumed++) {
                    entries[consumed].Dispose();
                }
            }
            pictures.Sort((a, b) => { int compare = a.Position.CompareTo(b.Position); return compare != 0 ? compare : a.Order.CompareTo(b.Order); });
            currentIndex = pictures.IndexOf(currentPicture);
            TrimCache();
            viewer.SetIndex(currentIndex, pictures.Count, indexReady);
        }
        private Task Load(ImageSnapshot snapshot, string error = null) => LoadCore(snapshot, error);

        private async Task LoadCore(ImageSnapshot snapshot, string error, PictureSource capturedSource = null) {
            if (viewer == null || viewer.IsClosing) {
                return;
            }
            Guid activeSession = session;
            int version = ++requestVersion;
            var requestedPicture = currentPicture;
            imageCancellation?.Cancel();
            imageCancellation?.Dispose();
            imageCancellation = CancellationTokenSource.CreateLinkedTokenSource(cancellation.Token);
            var token = imageCancellation.Token;
            currentSnapshot = null;
            shownPicture = null;
            shownLocateAnchor?.Dispose();
            shownLocateAnchor = null;
            viewer.SetLoading(version);
            LocateAnchor candidate = null;
            try {
                if (error != null) {
                    viewer.SetError(error);
                    return;
                }
                if (capturedSource != null) {
                    candidate = LocateAnchor.Capture(requestedPicture);
                    string instance = requestedPicture.DrawingId ?? requestedPicture.Position.ToString(CultureInfo.InvariantCulture);
                    bool inline = requestedPicture.Inline;
                    var readClock = System.Diagnostics.Stopwatch.StartNew();
                    snapshot = await Task.Run(() => {
                        token.ThrowIfCancellationRequested();
                        var result = capturedSource.Read(activeSession, instance, inline);
                        token.ThrowIfCancellationRequested();
                        return result;
                    }, token);
                    capturedSource = null;
                    DiagnosticLog.Write("SnapshotReadMs=" + readClock.ElapsedMilliseconds);
                }
                else {
                    if (snapshot == null) {
                        snapshot = ReadPicture(requestedPicture, activeSession, token);
                    }
                    candidate = LocateAnchor.Capture(requestedPicture);
                }

                string hash = await Task.Run(() => { token.ThrowIfCancellationRequested(); return Hash(snapshot); }, token);
                BitmapSource bitmap;
                if (cache.TryGetValue(requestedPicture, out CachedImage cached) && cached.Hash == hash) {
                    bitmap = cached.Bitmap;
                }
                else {
                    var decodeClock = System.Diagnostics.Stopwatch.StartNew();
                    bitmap = await Decode(snapshot, token);
                    DiagnosticLog.Write("ImageDecodeMs=" + decodeClock.ElapsedMilliseconds);
                }

                if (session != activeSession || version != requestVersion || viewer == null || viewer.IsClosing || token.IsCancellationRequested) {
                    return;
                }

                var loadedViewer = viewer;
                if (!await loadedViewer.SetImageAsync(bitmap, version) || session != activeSession ||
                    version != requestVersion || viewer != loadedViewer || loadedViewer.IsClosing || token.IsCancellationRequested) {
                    return;
                }
                currentSnapshot = snapshot;
                if (currentIndex >= 0) {
                    Store(requestedPicture, hash, bitmap);
                }

                shownPicture = requestedPicture;
                shownLocateAnchor = candidate;
                candidate = null;
                DiagnosticLog.Write("ImageShown=" + bitmap.PixelWidth + "x" + bitmap.PixelHeight);
            }
            catch (OperationCanceledException) { }
            catch (Exception ex) {
                Diagnose(ex);
                if (session == activeSession && version == requestVersion && viewer != null && !viewer.IsClosing && !token.IsCancellationRequested) {
                    viewer.SetError((ex as ImageReadException)?.Code);
                }
            }
            finally { candidate?.Dispose(); }
        }
        private ImageSnapshot ReadPicture(PictureIndexEntry entry, Guid activeSession, CancellationToken token) {
            wordDispatcher.VerifyAccess();
            try {
                return entry.Read(activeSession, token);
            }
            finally {
                if (session == activeSession) {
                    viewer?.RefreshPointer();
                }
            }
        }
        private async Task<BitmapSource> Decode(ImageSnapshot snapshot, CancellationToken token) {
            await decodeGate.WaitAsync(token);
            try {
                return await Task.Run(() => ImageDecoder(snapshot, token), token);
            }
            finally { decodeGate.Release(); }
        }
        private static string Hash(ImageSnapshot snapshot) {
            using (var sha = SHA256.Create()) {
                return Convert.ToBase64String(sha.ComputeHash(snapshot.GetBytes())) + ":" + snapshot.Crop.Left + ":" + snapshot.Crop.Top + ":" + snapshot.Crop.Right + ":" + snapshot.Crop.Bottom;
            }
        }
        private void Store(PictureIndexEntry entry, string hash, BitmapSource bitmap) {
            cache[entry] = new CachedImage { Hash = hash, Bitmap = bitmap };
            TrimCache();
        }
        private void TrimCache() {
            foreach (var key in cache.Keys.Where(k => Math.Abs(pictures.IndexOf(k) - currentIndex) > 1).ToArray()) {
                cache.Remove(key);
            }
        }
        private async void Navigate(int direction) {
            int target = currentIndex + direction;
            if (currentIndex < 0 || target < 0 || target >= pictures.Count || viewer == null || viewer.IsClosing) {
                return;
            }

            currentIndex = target;
            currentPicture = pictures[target];
            viewer.SetIndex(currentIndex, pictures.Count, indexReady);
            Guid activeSession = session;
            await Load(null);
            if (session == activeSession && viewer != null && currentSnapshot != null) {
                Prefetch(activeSession, requestVersion);
            }
        }
        private async void Retry() {
            if (viewer == null || currentIndex < 0) {
                return;
            }

            Guid activeSession = session;
            await Load(null);
            if (session == activeSession && viewer != null && currentSnapshot != null) {
                Prefetch(activeSession, requestVersion);
            }
        }
        private async void Prefetch(Guid activeSession, int version) {
            // Only immutable data reaches the decoder; COM extraction happens before each await.
            if (currentSnapshot == null || currentIndex < 0) {
                return;
            }

            var activeViewer = viewer;
            if (activeViewer == null || activeViewer.IsClosing || session != activeSession || version != requestVersion) {
                return;
            }
            try {
                await activeViewer.WaitForPresentationAsync(imageCancellation.Token);
            }
            catch (OperationCanceledException) { return; }
            if (session != activeSession || version != requestVersion || viewer != activeViewer || activeViewer.IsClosing) {
                return;
            }

            foreach (var targetPicture in pictures.Where((p, i) => Math.Abs(i - currentIndex) == 1).ToArray()) {
                if (session != activeSession || version != requestVersion || viewer != activeViewer || activeViewer.IsClosing) {
                    return;
                }

                if (cache.ContainsKey(targetPicture)) {
                    continue;
                }

                try {
                    var token = imageCancellation.Token;
                    DiagnosticLog.Write("PrefetchStarting Session=" + activeSession + " Version=" + version);
                    var snapshot = ReadPicture(targetPicture, activeSession, token);
                    string hash = Hash(snapshot);
                    var bitmap = await Decode(snapshot, token);
                    if (session != activeSession || version != requestVersion || token.IsCancellationRequested) {
                        return;
                    }

                    Store(targetPicture, hash, bitmap);
                }
                catch (OperationCanceledException) { return; }
                catch (Exception ex) { Diagnose(ex); }
            }
        }
        private void Copy() {
            if (viewer == null || currentSnapshot == null) {
                return;
            }

            viewer.CopySnapshot(currentSnapshot);
        }
        private void Save() {
            wordDispatcher.VerifyAccess();
            if (viewer == null || currentSnapshot == null) {
                return;
            }

            try {
                viewer.SaveSnapshot(currentSnapshot, document.Name, string.IsNullOrEmpty(document.Path), Math.Max(1, currentIndex + 1));
            }
            catch (Exception ex) { Diagnose(ex); viewer.SetError("InstanceInvalid"); }
        }
        private CultureInfo Language() {
            CultureInfo culture;
            try {
                culture = CultureInfo.GetCultureInfo(application.LanguageSettings.LanguageID[Office.MsoAppLanguageID.msoLanguageIDUI]);
            }
            catch { culture = CultureInfo.InstalledUICulture; }
            return CultureInfo.GetCultureInfo(culture.Name == "zh-CN" || culture.Name == "zh-SG" || culture.Name == "zh-Hans" ? "zh-CN" : "en");
        }
        private void DocumentBeforeClose(WordInterop.Document doc, ref bool cancel) {
            activeLocate?.Cancel(LocateCancelReason.SourceUnavailable);
            locateSteps.Clear();
            // Word can supply a different COM wrapper in event callbacks. Compare live
            // FullName values as well, so Save As since the last preview is covered.
            foreach (var cachedDocument in documentIndexes.Keys.ToArray()) {
                bool remove;
                try {
                    remove = cachedDocument == doc || string.Equals(cachedDocument.FullName, doc.FullName, StringComparison.OrdinalIgnoreCase);
                }
                catch { remove = true; }
                if (remove) {
                    documentIndexes.Remove(cachedDocument);
                }
            }
            DiagnosticLog.Write("IndexCacheDocumentClosed");
            if (document != null && doc == document) {
                CloseViewer();
            }
        }
        private void Quit() {
            exiting = true;
            Dispose();
        }
        private void CheckSource() {
            try {
                if (!IsWindow(hwnd) || source == null) {
                    CloseViewer();
                    return;
                }
                var ignored = source.Document.Name;
            }
            catch { CloseViewer(); }
        }
        private void CloseViewer() {
            if (viewer != null) {
                viewer.CloseImmediately();
            }
            else {
                EndSession();
            }
        }
        private void WindowActivate(WordInterop.Document doc, WordInterop.Window window) {
            activeLocate?.Cancel(LocateCancelReason.WindowChanged);
        }
        private void SubmitLocate(int version, long clickedAt) {
            wordDispatcher.VerifyAccess();
            DiagnosticLog.Write("LocateSubmitted QueueMs=" + LocateScroll.MillisecondsSince(clickedAt).ToString("F1", CultureInfo.InvariantCulture));
            if (disposed || viewer == null || shownLocateAnchor == null || source == null || version != requestVersion) {
                return;
            }
            var anchor = shownLocateAnchor;
            shownLocateAnchor = null;
            try {
                if (!anchor.IsAlive()) {
                    anchor.Dispose();
                    return;
                }
                pendingLocate?.Dispose();
                lastLocateResult = null;
                pendingLocate = new LocateScroll(source, anchor, locateSteps, message => DiagnosticLog.Write(message), clickedAt);
            }
            catch (Exception ex) { anchor.Dispose(); Diagnose(ex); }
        }
        private void BeginClosing() {
            requestVersion++;
            imageCancellation?.Cancel();
            cancellation?.Cancel();
        }
        private void EndSession() {
            wordDispatcher.VerifyAccess();
            DiagnosticLog.Write("SessionEnded");
            lifetime.Stop();
            session = Guid.Empty;
            pending = false;
            requestVersion++;
            currentSnapshot = null;
            currentIndex = -1;
            currentPicture = null;
            shownPicture = null;
            initialBounds = null;
            indexReady = false;
            imageCancellation?.Cancel();
            imageCancellation?.Dispose();
            imageCancellation = null;
            foreach (var entry in pictures) {
                entry.Dispose();
            }

            pictures.Clear();
            cache.Clear();
            cancellation?.Cancel();
            cancellation?.Dispose();
            cancellation = null;
            viewer = null;
            EnableSource();
            var locate = pendingLocate;
            IntPtr locateHandle = hwnd;
            pendingLocate = null;
            if (!exiting && IsWindow(hwnd)) {
                bool located = locate != null;
                try {
                    source.Activate();
                    var currentSelection = source.Selection;
                    if (!located && selectedShape != null) {
                        bool sameShape = currentSelection.Type == WordInterop.WdSelectionType.wdSelectionShape &&
                            currentSelection.ShapeRange.Count == 1 && currentSelection.ShapeRange[1].ID == selectedShape.ID;
                        if (!sameShape) {
                            selectedShape.Select();
                        }
                    }
                    else if (!located && selection != null && (currentSelection.Range.Start != selection.Start || currentSelection.Range.End != selection.End)) {
                        selection.Select();
                    }
                }
                catch (Exception ex) { Diagnose(ex); }
                try {
                    if (!located && source.HorizontalPercentScrolled != horizontal) {
                        source.HorizontalPercentScrolled = horizontal;
                    }
                    if (!located && !SourceViewport.RestorePicture(source, initialRange, initialInline, initialDrawingId)) {
                        SourceViewport.RestoreSelection(source, selection);
                    }
                }
                catch (Exception ex) { Diagnose(ex); }
                try {
                    SetForegroundWindow(hwnd);
                    if (IsWindow(sourceFocus) && IsChild(hwnd, sourceFocus)) {
                        SetFocus(sourceFocus);
                    }

                    DiagnosticLog.Write("SourceRestored");
                }
                catch (Exception ex) { Diagnose(ex); }
            }
            ResetReferences();
            if (locate != null) {
                if (exiting || disposed) {
                    locate.Dispose();
                }
                else {
                    activeLocate?.Cancel();
                    activeLocate = locate;
                    IntPtr foreground = LocateInput.Foreground;
                    locate.Start(System.Windows.SystemParameters.ClientAreaAnimation, () =>
                        !disposed && !exiting && activeLocate == locate && session == Guid.Empty &&
                        IsWindow(locateHandle) && LocateInput.Foreground == foreground,
                        () => disposed || exiting || activeLocate != locate || session != Guid.Empty
                            ? LocateCancelReason.ControllerStopped
                            : !IsWindow(locateHandle) ? LocateCancelReason.SourceUnavailable : LocateCancelReason.WindowChanged);
                    locateCompletion = FinishLocate(locate);
                }
            }
        }
        private async Task FinishLocate(LocateScroll operation) {
            try {
                await operation.Completion;
            }
            finally {
                if (activeLocate == operation) {
                    lastLocateResult = operation.Result;
                    activeLocate = null;
                }
            }
        }
        private void EnableSource() {
            wordDispatcher.VerifyAccess();
            if (sourceDisabled && IsWindow(hwnd)) {
                EnableWindow(hwnd, true);
            }
            sourceDisabled = false;
        }
        private void ResetReferences() {
            pendingLocate?.Dispose();
            pendingLocate = null;
            shownLocateAnchor?.Dispose();
            shownLocateAnchor = null;
            if (initialRange != null && Marshal.IsComObject(initialRange)) {
                Marshal.ReleaseComObject(initialRange);
            }
            initialRange = null;
            initialDrawingId = null;
            source = null;
            document = null;
            selection = null;
            selectedShape = null;
            hwnd = IntPtr.Zero;
            sourceFocus = IntPtr.Zero;
        }
        private static void Diagnose(Exception ex) {
            DiagnosticLog.Write("Error=" + (ex is ImageReadException error ? error.Code : ex.GetType().Name) + " HRESULT=" + ex.HResult.ToString("X8"));
            // No exception message: Office messages can include file paths or document text.
            System.Diagnostics.Trace.WriteLine("WordLens: " + (ex is ImageReadException read ? read.Code : ex.GetType().Name) + " HRESULT=" + ex.HResult.ToString("X8"));
        }
        private Task OnWord(Guid activeSession, int version, Action action) {
            return wordDispatcher.InvokeAsync(() => {
                wordDispatcher.VerifyAccess();
                if (session != activeSession || (version >= 0 &&
                    (disposed || viewer == null || viewer.IsClosing || version != requestVersion))) {
                    return;
                }
                try {
                    action();
                }
                catch (Exception ex) { Diagnose(ex); }
            }).Task;
        }
        public void Dispose() {
            if (disposed) {
                return;
            }

            disposed = true;
            activeLocate?.Cancel();
            application.WindowBeforeDoubleClick -= BeforeDoubleClick;
            application.DocumentBeforeClose -= DocumentBeforeClose;
            application.WindowActivate -= WindowActivate;
            ((WordInterop.ApplicationEvents4_Event)application).Quit -= Quit;
            CloseViewer();
            // Word may stop pumping immediately after Quit/Shutdown. Release COM and
            // enable the source now; the stale session's asynchronous handoff is a no-op.
            if (session != Guid.Empty || source != null) {
                EndSession();
            }
            documentIndexes.Clear();
            locateSteps.Clear();
            viewerRuntime.Dispose();
            lifetime.Dispose();
            dispatcher.Dispose();
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct Point {
            public int X, Y;
        }
        [DllImport("user32.dll")] private static extern bool GetCursorPos(out Point point);
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern bool EnableWindow(IntPtr window, bool enabled);
        [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr window);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern IntPtr GetFocus();
        [DllImport("user32.dll")] private static extern IntPtr SetFocus(IntPtr window);
        [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr child);
    }
}