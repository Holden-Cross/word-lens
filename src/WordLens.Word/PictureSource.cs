using System;
using System.Linq;
using System.Runtime.InteropServices;
using WordLens.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    internal delegate string RangeXmlReader(WordInterop.Range range);

    // Word can omit a picture from a one-character Range.WordOpenXML (debug.docx).
    // Expand only for serialization; retain the original tracking range and map by
    // its ordinal among ALL inline objects, never by resource or a temporary Shape ID.
    internal sealed class PictureSource {
        private static long exportCount;
        internal static long ExportCount => System.Threading.Interlocked.Read(ref exportCount);
        private static string Export(WordInterop.Range range) {
            System.Threading.Interlocked.Increment(ref exportCount);
            var clock = System.Diagnostics.Stopwatch.StartNew();
            string xml = range.WordOpenXML;
            DiagnosticLog.Write("SourceExportMs=" + clock.ElapsedMilliseconds);
            return xml;
        }
        public string DrawingId {
            get; private set;
        }
        private FlatOpcPackage package;
        internal static string[] Ids(string xml, bool inline) => new FlatOpcPackage(xml).DrawingIds(inline);

        private static FlatOpcPackage Parse(string xml) {
            var clock = System.Diagnostics.Stopwatch.StartNew();
            var package = new FlatOpcPackage(xml);
            DiagnosticLog.Write("SourceParseMs=" + clock.ElapsedMilliseconds);
            return package;
        }

        public static PictureSource Capture(WordInterop.Range range, bool inline, string expectedId = null, System.Threading.CancellationToken token = default) =>
            CaptureWithReader(range, inline, expectedId, null, token);

        internal static PictureSource CaptureWithReader(WordInterop.Range range, bool inline, string expectedId, RangeXmlReader readXml, System.Threading.CancellationToken token = default) {
            token.ThrowIfCancellationRequested();
            string xml = readXml == null ? Export(range) : readXml(range);
            token.ThrowIfCancellationRequested();
            var package = Parse(xml);
            var ids = package.DrawingIds(inline);
            if (!inline) {
                ids = ids.Where(id => expectedId == null || id == expectedId).ToArray();
            }

            if (inline && ids.Length == 0) {
                if (range.StoryType != WordInterop.WdStoryType.wdMainTextStory || range.End - range.Start != 1 || range.InlineShapes.Count != 1) {
                    throw new ImageReadException("InstanceInvalid");
                }

                var paragraph = range.Duplicate;
                WordInterop.InlineShapes paragraphShapes = null;
                try {
                    paragraph.Expand(WordInterop.WdUnits.wdParagraph);
                    token.ThrowIfCancellationRequested();
                    xml = readXml == null ? Export(paragraph) : readXml(paragraph);
                    token.ThrowIfCancellationRequested();
                    package = Parse(xml);
                    ids = package.DrawingIds(true);
                    paragraphShapes = paragraph.InlineShapes;
                    int count = paragraphShapes.Count, ordinal = -1;
                    if (ids.Length != count || ids.Any(string.IsNullOrEmpty) || ids.Distinct().Count() != ids.Length) {
                        throw new ImageReadException("AmbiguousInstance");
                    }

                    for (int i = 1; i <= count; i++) {
                        WordInterop.InlineShape shape = null;
                        WordInterop.Range candidate = null;
                        try {
                            shape = paragraphShapes[i];
                            candidate = shape.Range;
                            if (candidate.Start == range.Start && candidate.End == range.End) {
                                if (ordinal >= 0) {
                                    throw new ImageReadException("AmbiguousInstance");
                                }

                                ordinal = i - 1;
                            }
                        }
                        finally {
                            if (candidate != null && Marshal.IsComObject(candidate)) {
                                Marshal.ReleaseComObject(candidate);
                            }

                            if (shape != null && Marshal.IsComObject(shape)) {
                                Marshal.ReleaseComObject(shape);
                            }
                        }
                    }
                    if (ordinal < 0) {
                        throw new ImageReadException("InstanceInvalid");
                    }

                    ids = new[] { ids[ordinal] };
                    DiagnosticLog.Write("SourceFallback=Paragraph ordinal=" + ordinal + " count=" + count);
                }
                finally {
                    if (paragraphShapes != null && Marshal.IsComObject(paragraphShapes)) {
                        Marshal.ReleaseComObject(paragraphShapes);
                    }

                    if (Marshal.IsComObject(paragraph)) {
                        Marshal.ReleaseComObject(paragraph);
                    }
                }
            }
            if (ids.Length != 1 || string.IsNullOrEmpty(ids[0])) {
                throw new ImageReadException("AmbiguousInstance");
            }

            if (expectedId != null && ids[0] != expectedId) {
                throw new ImageReadException("InstanceInvalid");
            }

            return new PictureSource { DrawingId = ids[0], package = package };
        }

        public ImageSnapshot Read(Guid session, string instance, bool inline, bool metadataOnly = false) =>
            package.Read(session, instance, DrawingId, inline, metadataOnly);
    }
}