using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using WordLens.Core;
using Office = Microsoft.Office.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    internal sealed class PictureIndexBuilder {
        internal const int BlockSize = 32;
        private sealed class Candidate : IDisposable {
            internal PictureIndexEntry Entry;
            internal int Start, End, Ordinal;
            public void Dispose() {
                Entry?.Dispose();
                Entry = null;
            }
        }
        internal sealed class AnchorBlock {
            internal int Start, End;
            internal Dictionary<string, DrawingMetadata> Metadata;
        }
        internal sealed class Progress {
            internal int NextInline = 1;
            internal int InlineCount, ShapeCount;
            internal readonly List<DocumentIndexCache.Item> Items = new List<DocumentIndexCache.Item>();
            internal readonly List<AnchorBlock> Anchors = new List<AnchorBlock>();
            internal readonly HashSet<string> CompletedFloating = new HashSet<string>();

            // Published snapshots are immutable; a resumed builder owns a separate working copy.
            internal Progress Copy() {
                var copy = new Progress { NextInline = NextInline, InlineCount = InlineCount, ShapeCount = ShapeCount };
                copy.Items.AddRange(Items);
                copy.Anchors.AddRange(Anchors);
                copy.CompletedFloating.UnionWith(CompletedFloating);
                return copy;
            }
        }
        private sealed class ParsedBlock {
            internal DrawingMetadata[] Metadata;
            internal long Milliseconds;
        }
        internal int ExportCount {
            get; private set;
        }
        internal int CandidateCount {
            get; private set;
        }
        internal int FallbackCount {
            get; private set;
        }
        internal long ElapsedMilliseconds {
            get; private set;
        }
        internal long MaxBatchMilliseconds {
            get; private set;
        }
        internal long EnumerationMilliseconds {
            get; private set;
        }
        internal long ExportMilliseconds {
            get; private set;
        }
        internal long ParseMilliseconds {
            get; private set;
        }
        internal long MaxExportMilliseconds {
            get; private set;
        }
        internal int PeakXmlCharacters {
            get; private set;
        }
        private readonly Stopwatch batch = new Stopwatch();
        private Action refreshCursor;
        private Action publishEntries;
        private Dispatcher ownerDispatcher;
        private CancellationToken exportToken;
        private Progress progress;

        private void Add(PictureIndexEntry entry, List<PictureIndexEntry> result) {
            // Capture before ownership transfers to the preview publisher.
            try {
                progress?.Items.Add(DocumentIndexCache.CaptureItem(entry));
            }
            catch { entry.Dispose(); throw; }
            result.Add(entry);
        }

        private void EndBatch() {
            batch.Stop();
            publishEntries?.Invoke();
            MaxBatchMilliseconds = Math.Max(MaxBatchMilliseconds, batch.ElapsedMilliseconds);
            batch.Reset();
            refreshCursor?.Invoke();
        }
        private async Task Yield(Dispatcher dispatcher, CancellationToken token) {
            EndBatch();
            await dispatcher.InvokeAsync(() => { }, DispatcherPriority.Background);
            token.ThrowIfCancellationRequested();
            batch.Start();
        }
        private static void Release(object value) {
            if (value != null && Marshal.IsComObject(value)) {
                Marshal.ReleaseComObject(value);
            }
        }
        private string Export(WordInterop.Range range) {
            ownerDispatcher.VerifyAccess();
            exportToken.ThrowIfCancellationRequested();
            var clock = Stopwatch.StartNew();
            try {
                ExportCount++;
                string xml = range.WordOpenXML;
                exportToken.ThrowIfCancellationRequested();
                PeakXmlCharacters = Math.Max(PeakXmlCharacters, xml?.Length ?? 0);
                return xml;
            }
            finally {
                ExportMilliseconds += clock.ElapsedMilliseconds;
                MaxExportMilliseconds = Math.Max(MaxExportMilliseconds, clock.ElapsedMilliseconds);
                refreshCursor?.Invoke();
            }
        }
        private static ParsedBlock Parse(string xml, int inlineCount, CancellationToken token) {
            var clock = Stopwatch.StartNew();
            var metadata = FlatOpcReader.ReadMetadataBatch(xml, inlineCount, token);
            return new ParsedBlock { Metadata = metadata, Milliseconds = clock.ElapsedMilliseconds };
        }
        private async Task<DrawingMetadata[]> ReadBlock(WordInterop.Range range, int inlineCount, CancellationToken token) {
            token.ThrowIfCancellationRequested();
            string xml = Export(range);
            EndBatch();
            try {
                // Only the independent XML string and scalar values are captured by the worker.
                var parsed = await Task.Run(() => Parse(xml, inlineCount, token), token);
                token.ThrowIfCancellationRequested();
                ParseMilliseconds += parsed.Milliseconds;
                return parsed.Metadata;
            }
            catch (ImageReadException ex) { DiagnosticLog.Write("IndexBlockFallback=" + ex.Code); return null; }
            catch (System.Xml.XmlException) { DiagnosticLog.Write("IndexBlockFallback=InvalidXml"); return null; }
            finally { xml = null; batch.Start(); }
        }
        private static bool Accepted(DrawingMetadata metadata) => metadata != null &&
            (metadata.ErrorCode == null || metadata.ErrorCode == "MissingCachedImage");
        private static Dictionary<string, DrawingMetadata> Anchors(DrawingMetadata[] metadata) => metadata
            .Where(m => !m.Inline && !string.IsNullOrEmpty(m.DrawingId)).GroupBy(m => m.DrawingId)
            .ToDictionary(g => g.Key, g => g.Count() == 1 ? g.First() : null);
        private void Accept(Candidate candidate, DrawingMetadata metadata, List<PictureIndexEntry> result) {
            if (!Accepted(metadata)) {
                DiagnosticLog.Write("IndexSkipped=" + (metadata?.ErrorCode ?? "AmbiguousInstance"));
                candidate.Dispose();
                return;
            }
            candidate.Entry.DrawingId = metadata.DrawingId;
            var entry = candidate.Entry;
            candidate.Entry = null;
            Add(entry, result);
        }
        private void Fallback(Candidate candidate, List<PictureIndexEntry> result) {
            if (candidate.Entry == null) {
                return;
            }

            FallbackCount++;
            var entry = candidate.Entry;
            candidate.Entry = null;
            var range = entry.Range;
            entry.Range = null;
            try {
                Add(PictureIndexEntry.CreateWithReader(range, entry.Inline, entry.DrawingId, entry.Order, Export), result);
            }
            catch (ImageReadException ex) { DiagnosticLog.Write("IndexSkipped=" + ex.Code); }
            catch (System.Xml.XmlException) { DiagnosticLog.Write("IndexSkipped=InvalidXml"); }
            finally { refreshCursor?.Invoke(); }
        }

        // COM objects and cleanup stay on the calling UI thread; at most one XML block is in flight.
        internal async Task<List<PictureIndexEntry>> Build(WordInterop.Application application, WordInterop.Document document,
            Dispatcher dispatcher, CancellationToken token, Action refresh = null, Action<IReadOnlyList<PictureIndexEntry>> publish = null,
            Progress resume = null, Action<Progress> checkpoint = null) {
            dispatcher.VerifyAccess();
            ownerDispatcher = dispatcher;
            exportToken = token;
            refreshCursor = refresh;
            progress = resume?.Copy() ?? (checkpoint == null ? null : new Progress());
            var elapsed = Stopwatch.StartNew();
            var result = new List<PictureIndexEntry>();
            // Ownership transfers on callback invocation, including callback failures.
            // With no publisher, the completed result retains the original return contract.
            publishEntries = () => {
                token.ThrowIfCancellationRequested();
                if (publish == null || result.Count == 0) {
                    return;
                }
                var entries = result.ToArray();
                result.Clear();
                publish(entries);
            };
            var anchors = progress?.Anchors ?? new List<AnchorBlock>();
            void Commit() {
                token.ThrowIfCancellationRequested();
                if (progress != null) {
                    checkpoint?.Invoke(progress.Copy());
                }
            }
            var floating = new List<Candidate>();
            WordInterop.InlineShapes inlineShapes = null;
            WordInterop.Shapes shapes = null;
            bool completed = false;
            try {
                token.ThrowIfCancellationRequested();
                batch.Start();
                inlineShapes = document.InlineShapes;
                shapes = document.Shapes;
                int inlineCount = inlineShapes.Count, shapeCount = shapes.Count;
                if (resume != null && (resume.InlineCount != inlineCount || resume.ShapeCount != shapeCount)) {
                    throw new ImageReadException("InstanceInvalid");
                }
                if (progress != null) {
                    progress.InlineCount = inlineCount;
                    progress.ShapeCount = shapeCount;
                }
                for (int first = resume?.NextInline ?? 1; first <= inlineCount; first += BlockSize) {
                    var candidates = new List<Candidate>();
                    WordInterop.Range block = null;
                    try {
                        int last = Math.Min(first + BlockSize - 1, inlineCount);
                        bool mainStory = true;
                        for (int n = first; n <= last; n++) {
                            token.ThrowIfCancellationRequested();
                            var clock = Stopwatch.StartNew();
                            WordInterop.InlineShape shape = null;
                            WordInterop.Range range = null;
                            try {
                                shape = inlineShapes[n];
                                range = shape.Range;
                                var candidate = new Candidate { Start = range.Start, End = range.End, Ordinal = n - first };
                                candidates.Add(candidate);
                                bool body = range.StoryType == WordInterop.WdStoryType.wdMainTextStory;
                                mainStory &= body;
                                var type = shape.Type;
                                if (body && (type == WordInterop.WdInlineShapeType.wdInlineShapePicture || type == WordInterop.WdInlineShapeType.wdInlineShapeLinkedPicture)) {
                                    candidate.Entry = new PictureIndexEntry { Range = range.Duplicate, Inline = true, Position = candidate.Start, Order = n };
                                    CandidateCount++;
                                }
                            }
                            finally { Release(range); Release(shape); EnumerationMilliseconds += clock.ElapsedMilliseconds; }
                            if (batch.ElapsedMilliseconds >= 8) {
                                await Yield(dispatcher, token);
                            }
                        }
                        DrawingMetadata[] metadata = null;
                        if (mainStory && candidates.Any(c => c.Entry != null)) {
                            block = document.Range(candidates[0].Start, candidates[candidates.Count - 1].End);
                            metadata = await ReadBlock(block, candidates.Count, token);
                        }
                        token.ThrowIfCancellationRequested();
                        var inlines = metadata?.Where(m => m.Inline).ToArray();
                        bool mapped = inlines != null && inlines.Length == candidates.Count &&
                            inlines.All(m => m.ErrorCode != "AmbiguousInstance") &&
                            block.Start == candidates[0].Start && block.End == candidates[candidates.Count - 1].End;
                        if (metadata != null) {
                            var values = Anchors(metadata);
                            if (values.Count > 0) {
                                anchors.Add(new AnchorBlock { Start = block.Start, End = block.End, Metadata = values });
                            }
                        }
                        foreach (var candidate in candidates) {
                            if (candidate.Entry != null) {
                                // Reject stale ordinal mappings after an asynchronous boundary.
                                if (mapped && candidate.Entry.Range.Start == candidate.Start && candidate.Entry.Range.End == candidate.End) {
                                    Accept(candidate, inlines[candidate.Ordinal], result);
                                }
                                else {
                                    Fallback(candidate, result);
                                }
                            }
                            if (batch.ElapsedMilliseconds >= 8) {
                                await Yield(dispatcher, token);
                            }
                        }
                    }
                    finally {
                        Release(block);
                        foreach (var candidate in candidates) {
                            candidate.Dispose();
                        }
                    }
                    if (progress != null) {
                        progress.NextInline = Math.Min(first + BlockSize, inlineCount + 1);
                    }
                    Commit();
                    await Yield(dispatcher, token);
                }

                // Floating identities are independent of inline ordinals. Reuse scalar metadata where covered.
                for (int n = 1; n <= shapeCount; n++) {
                    token.ThrowIfCancellationRequested();
                    var clock = Stopwatch.StartNew();
                    WordInterop.Shape shape = null;
                    WordInterop.Range range = null;
                    try {
                        shape = shapes[n];
                        if ((shape.Type == Office.MsoShapeType.msoPicture || shape.Type == Office.MsoShapeType.msoLinkedPicture) &&
                            (progress == null || !progress.CompletedFloating.Contains(shape.ID.ToString(CultureInfo.InvariantCulture)))) {
                            string id = shape.ID.ToString(CultureInfo.InvariantCulture);
                            range = shape.Anchor;
                            if (range.StoryType == WordInterop.WdStoryType.wdMainTextStory) {
                                var candidate = new Candidate {
                                    Start = range.Start,
                                    Entry = new PictureIndexEntry {
                                        Range = range.Duplicate,
                                        Inline = false,
                                        DrawingId = id,
                                        Order = inlineCount + n
                                    }
                                };
                                floating.Add(candidate);
                                CandidateCount++;
                                candidate.Entry.Range.Expand(WordInterop.WdUnits.wdParagraph);
                                candidate.Entry.Position = candidate.Entry.Range.Start;
                                candidate.End = candidate.Entry.Range.End;
                                var cached = anchors.FirstOrDefault(a => a.Start <= candidate.Start && candidate.Start < a.End && a.Metadata.ContainsKey(candidate.Entry.DrawingId));
                                if (cached != null && cached.Metadata[candidate.Entry.DrawingId] is DrawingMetadata cachedValue && cachedValue.ErrorCode != "AmbiguousInstance") {
                                    Accept(candidate, cachedValue, result);
                                    if (progress != null) {
                                        progress.CompletedFloating.Add(id);
                                    }
                                    Commit();
                                }
                            }
                        }
                    }
                    finally { Release(range); Release(shape); EnumerationMilliseconds += clock.ElapsedMilliseconds; }
                    if (batch.ElapsedMilliseconds >= 8) {
                        await Yield(dispatcher, token);
                    }
                }
                var pending = floating.Where(c => c.Entry != null).OrderBy(c => c.Entry.Position).ThenBy(c => c.Entry.Order).ToArray();
                for (int first = 0; first < pending.Length;) {
                    token.ThrowIfCancellationRequested();
                    int last = Math.Min(first + BlockSize, pending.Length);
                    WordInterop.Range block = null;
                    WordInterop.InlineShapes contained = null;
                    try {
                        block = document.Range(pending[first].Entry.Position, pending.Take(last).Skip(first).Max(c => c.End));
                        contained = block.InlineShapes;
                        int count = contained.Count;
                        // Sparse floating anchors must not accidentally serialize a document full of inline images.
                        if (count > BlockSize && last > first + 1) {
                            Release(contained);
                            contained = null;
                            Release(block);
                            block = null;
                            last = first + 1;
                            block = pending[first].Entry.Range.Duplicate;
                            contained = block.InlineShapes;
                            count = contained.Count;
                        }
                        var metadata = await ReadBlock(block, count, token);
                        token.ThrowIfCancellationRequested();
                        var values = metadata == null ? null : Anchors(metadata);
                        for (int i = first; i < last; i++) {
                            var candidate = pending[i];
                            string id = candidate.Entry.DrawingId;
                            if (candidate.Entry.Range.Start == candidate.Entry.Position && candidate.Entry.Range.End == candidate.End &&
                                values != null && values.TryGetValue(candidate.Entry.DrawingId, out DrawingMetadata match) && match != null && match.ErrorCode != "AmbiguousInstance") {
                                Accept(candidate, match, result);
                            }
                            else {
                                Fallback(candidate, result);
                            }
                            if (progress != null) {
                                progress.CompletedFloating.Add(id);
                            }

                            if (batch.ElapsedMilliseconds >= 8) {
                                await Yield(dispatcher, token);
                            }
                        }
                    }
                    finally { Release(contained); Release(block); }
                    first = last;
                    Commit();
                    await Yield(dispatcher, token);
                }
                token.ThrowIfCancellationRequested();
                publishEntries();
                completed = true;
                return result;
            }
            finally {
                publishEntries = null;
                EndBatch();
                foreach (var candidate in floating) {
                    candidate.Dispose();
                }

                if (!completed) {
                    foreach (var entry in result) {
                        entry.Dispose();
                    }
                }

                Release(inlineShapes);
                Release(shapes);
                ElapsedMilliseconds = elapsed.ElapsedMilliseconds;
                DiagnosticLog.Write("IndexElapsedMs=" + ElapsedMilliseconds + " Candidates=" + CandidateCount + " BlockExports=" + ExportCount +
                    " Fallbacks=" + FallbackCount + " EnumerationMs=" + EnumerationMilliseconds + " ExportMs=" + ExportMilliseconds +
                    " ParseMs=" + ParseMilliseconds + " MaxUiBatchMs=" + MaxBatchMilliseconds + " MaxExportMs=" + MaxExportMilliseconds + " PeakXmlChars=" + PeakXmlCharacters);
                refreshCursor = null;
                progress = null;
            }
        }
    }
}