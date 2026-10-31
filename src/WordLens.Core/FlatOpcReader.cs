using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml;
using System.Xml.Linq;

namespace WordLens.Core {
    public sealed class DrawingMetadata {
        public string DrawingId {
            get;
        }
        public bool Inline {
            get;
        }
        public int Ordinal {
            get;
        }
        public string ErrorCode {
            get;
        }
        internal DrawingMetadata(string id, bool inline, int ordinal, string error) {
            DrawingId = id;
            Inline = inline;
            Ordinal = ordinal;
            ErrorCode = error;
        }
    }

    // Never resolves external relationships or falls back to a different drawing.
    public static class FlatOpcReader {
        public static ImageSnapshot Read(string xml, Guid session, string instance, string drawingId, bool inline, bool metadataOnly = false) =>
            new FlatOpcPackage(xml).Read(session, instance, drawingId, inline, metadataOnly);

        public static DrawingMetadata[] ReadMetadataBatch(string xml, int inlineObjectCount, CancellationToken token = default(CancellationToken)) =>
            FlatOpcPackage.ReadMetadataBatch(xml, inlineObjectCount, token);
    }

    // Owns a private, read-only XML tree. No COM objects or mutable XML escape this object.
    public sealed class FlatOpcPackage {
        private readonly XElement[] parts;
        public FlatOpcPackage(string xml) {
            parts = Parse(xml);
        }
        private static readonly XNamespace P = "http://schemas.microsoft.com/office/2006/xmlPackage";
        private static readonly XNamespace Wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace Pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        public string[] DrawingIds(bool inline) => Main(parts).Descendants(Wp + (inline ? "inline" : "anchor"))
            .Select(d => (string)d.Element(Wp + "docPr")?.Attribute("id")).ToArray();

        public ImageSnapshot Read(Guid session, string instance, string drawingId, bool inline, bool metadataOnly = false) {
            var drawings = Main(parts).Descendants(Wp + (inline ? "inline" : "anchor"))
                .Where(d => drawingId == null || (string)d.Element(Wp + "docPr")?.Attribute("id") == drawingId).ToArray();
            if (drawings.Length != 1) {
                throw new ImageReadException("AmbiguousInstance");
            }

            return ReadDrawing(parts, drawings[0], session, instance, metadataOnly);
        }

        // One parse per exported range. Results contain no XML or image bytes and are safe across threads.
        public static DrawingMetadata[] ReadMetadataBatch(string xml, int inlineObjectCount, CancellationToken token = default(CancellationToken)) {
            token.ThrowIfCancellationRequested();
            var parts = Parse(xml);
            var main = Main(parts);
            var results = new List<DrawingMetadata>();
            foreach (bool inline in new[] { true, false }) {
                var drawings = main.Descendants(Wp + (inline ? "inline" : "anchor")).ToArray();
                var ids = drawings.Select(d => (string)d.Element(Wp + "docPr")?.Attribute("id")).ToArray();
                var duplicates = new HashSet<string>(ids.GroupBy(id => id).Where(g => g.Count() > 1).Select(g => g.Key));
                bool ambiguousInline = inline && (drawings.Length != inlineObjectCount || ids.Any(string.IsNullOrEmpty) || duplicates.Count > 0);
                for (int i = 0; i < drawings.Length; i++) {
                    token.ThrowIfCancellationRequested();
                    string error = null;
                    if (ambiguousInline || string.IsNullOrEmpty(ids[i]) || duplicates.Contains(ids[i])) {
                        error = "AmbiguousInstance";
                    }
                    else {
                        try {
                            ReadDrawing(parts, drawings[i], Guid.Empty, ids[i], true);
                        }
                        catch (ImageReadException ex) { error = ex.Code; }
                    }
                    results.Add(new DrawingMetadata(ids[i], inline, i, error));
                }
            }
            return results.ToArray();
        }

        private static XElement[] Parse(string xml) {
            if (xml == null) {
                throw new ImageReadException("InvalidPackage");
            }

            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            XDocument doc;
            using (var input = XmlReader.Create(new StringReader(xml), settings)) {
                doc = XDocument.Load(input);
            }

            var parts = doc.Root?.Elements(P + "part").ToArray();
            if (parts == null) {
                throw new ImageReadException("InvalidPackage");
            }

            return parts;
        }
        private static XElement Main(XElement[] parts) {
            var main = parts.SingleOrDefault(p => (string)p.Attribute(P + "name") == "/word/document.xml");
            if (main == null) {
                throw new ImageReadException("InvalidPackage");
            }

            return main;
        }
        private static ImageSnapshot ReadDrawing(XElement[] parts, XElement drawing, Guid session, string instance, bool metadataOnly) {
            var picture = drawing.Descendants(Pic + "pic").SingleOrDefault();
            if (picture == null) {
                throw new ImageReadException("UnsupportedImage");
            }

            var geometry = picture.Descendants(A + "prstGeom").SingleOrDefault();
            if (picture.Descendants(A + "custGeom").Any() || geometry == null || (string)geometry.Attribute("prst") != "rect") {
                throw new ImageReadException("UnsupportedCrop");
            }

            var fill = picture.Element(Pic + "blipFill");
            if (fill == null || fill.Element(A + "tile") != null) {
                throw new ImageReadException("UnsupportedCrop");
            }

            var fillRect = fill.Element(A + "stretch")?.Element(A + "fillRect");
            if (fillRect == null || fillRect.Attributes().Any(a => a.Value != "0")) {
                throw new ImageReadException("UnsupportedCrop");
            }

            var embed = (string)fill.Element(A + "blip")?.Attribute(R + "embed");
            if (string.IsNullOrEmpty(embed)) {
                throw new ImageReadException("MissingCachedImage");
            }

            var rels = parts.SingleOrDefault(p => (string)p.Attribute(P + "name") == "/word/_rels/document.xml.rels");
            var relationship = rels?.Descendants(Rel + "Relationship").SingleOrDefault(r => (string)r.Attribute("Id") == embed);
            if (relationship == null || (string)relationship.Attribute("TargetMode") == "External" ||
                (string)relationship.Attribute("Type") != R.NamespaceName + "/image") {
                throw new ImageReadException("MissingCachedImage");
            }

            string target = (string)relationship.Attribute("Target");
            if (string.IsNullOrEmpty(target) || target.Contains("\\")) {
                throw new ImageReadException("InvalidPackage");
            }

            var resolved = new Uri(new Uri("https://package.invalid/word/document.xml"), target);
            if (resolved.Host != "package.invalid" || resolved.Scheme != "https" || resolved.Query.Length != 0 || resolved.Fragment.Length != 0) {
                throw new ImageReadException("InvalidPackage");
            }

            var image = parts.SingleOrDefault(p => (string)p.Attribute(P + "name") == Uri.UnescapeDataString(resolved.AbsolutePath));
            if (image == null) {
                throw new ImageReadException("MissingCachedImage");
            }

            string type = (string)image.Attribute(P + "contentType");
            if (type != "image/png" && type != "image/jpeg" && type != "image/bmp") {
                throw new ImageReadException("UnsupportedImage");
            }

            string data = image.Element(P + "binaryData")?.Value;
            if (string.IsNullOrWhiteSpace(data)) {
                throw new ImageReadException("MissingCachedImage");
            }

            var rect = fill.Element(A + "srcRect");
            var crop = rect == null ? Crop.None : new Crop(Value(rect, "l"), Value(rect, "t"), Value(rect, "r"), Value(rect, "b"));
            bool matchingOrientation = !picture.Descendants(A + "xfrm").Attributes()
                .Any(a => (a.Name.LocalName == "rot" && a.Value != "0") ||
                    ((a.Name.LocalName == "flipH" || a.Name.LocalName == "flipV") && a.Value != "0" && a.Value != "false"));
            return new ImageSnapshot(session, instance ?? (string)drawing.Element(Wp + "docPr")?.Attribute("id"),
                metadataOnly ? new byte[0] : Convert.FromBase64String(data), type, crop, matchingOrientation);
        }
        private static int Value(XElement element, string name) {
            string value = (string)element.Attribute(name);
            if (value == null) {
                return 0;
            }

            if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int result)) {
                throw new ImageReadException("UnsupportedCrop");
            }

            return result;
        }
    }
}