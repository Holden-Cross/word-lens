using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Xml;
using System.Xml.Linq;
using WordLens.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    internal delegate string RangeXmlReader(WordInterop.Range range);

    // Word can omit a picture from a one-character Range.WordOpenXML (debug.docx).
    // Expand only for serialization; retain the original tracking range and map by
    // its ordinal among ALL inline objects, never by resource or a temporary Shape ID.
    internal sealed class PictureSource {
        public string Xml {
            get; private set;
        }
        public string DrawingId {
            get; private set;
        }
        private static readonly XNamespace P = "http://schemas.microsoft.com/office/2006/xmlPackage";
        private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

        internal static string[] Ids(string xml, bool inline) {
            if (xml == null) {
                throw new ImageReadException("InvalidPackage");
            }

            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            using (var reader = XmlReader.Create(new StringReader(xml), settings)) {
                var main = XDocument.Load(reader).Root?.Elements(P + "part")
                    .SingleOrDefault(p => (string)p.Attribute(P + "name") == "/word/document.xml");
                if (main == null) {
                    throw new ImageReadException("InvalidPackage");
                }

                return main.Descendants(Wp + (inline ? "inline" : "anchor"))
                    .Select(d => (string)d.Element(Wp + "docPr")?.Attribute("id")).ToArray();
            }
        }

        public static PictureSource Capture(WordInterop.Range range, bool inline, string expectedId = null) =>
            CaptureWithReader(range, inline, expectedId, null);

        internal static PictureSource CaptureWithReader(WordInterop.Range range, bool inline, string expectedId, RangeXmlReader readXml) {
            string xml = readXml == null ? range.WordOpenXML : readXml(range);
            var ids = Ids(xml, inline);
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
                    xml = readXml == null ? paragraph.WordOpenXML : readXml(paragraph);
                    ids = Ids(xml, true);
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

            return new PictureSource { Xml = xml, DrawingId = ids[0] };
        }

        public ImageSnapshot Read(Guid session, string instance, bool inline, bool metadataOnly = false) =>
            FlatOpcReader.Read(Xml, session, instance, DrawingId, inline, metadataOnly);
    }
}