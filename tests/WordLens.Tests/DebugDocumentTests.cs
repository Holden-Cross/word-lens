using System;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Xml.Linq;
using WordLens.Core;
using WordLens.Viewer;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static string FixtureContent(string xml) {
            // This fixture's WordOpenXML regenerates revision/empty-paragraph IDs even on
            // repeated read-only serialization. Compare every other XML node and byte.
            var package = XDocument.Parse(DocumentContent(xml));
            XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            XNamespace w14 = "http://schemas.microsoft.com/office/word/2010/wordml";
            foreach (var attribute in package.Descendants().Attributes().Where(a => a.Name.Namespace == w && a.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal)).ToArray()) {
                attribute.Remove();
            }

            foreach (var attribute in package.Descendants().Attributes(w14 + "paraId").ToArray()) {
                attribute.Remove();
            }

            foreach (var ids in package.Descendants(w + "rsids").ToArray()) {
                ids.Remove();
            }

            return package.ToString(SaveOptions.DisableFormatting);
        }

        // Opt-in regression against the original fixture in desktop Word. Does not save it.
        private static void DebugDocumentTest() {
            var app = (WordInterop.Application)Marshal.GetActiveObject("Word.Application");
            var document = app.ActiveDocument;
            if (!string.Equals(document.FullName, System.IO.Path.Combine(System.IO.Directory.GetCurrentDirectory(), "artifacts", "debug.docx"), StringComparison.OrdinalIgnoreCase)) {
                throw new Exception("Expected workspace debug fixture.");
            }

            var window = app.ActiveWindow;
            var selection = app.Selection.Range.Duplicate;
            int vertical = window.VerticalPercentScrolled, horizontal = window.HorizontalPercentScrolled;
            var before = FixtureContent(document.WordOpenXML);
            Check(FixtureContent(document.WordOpenXML) == before, "Repeated fixture serialization preserves content excluding generated IDs");
            bool saved = document.Saved;
            uint clipboard = GetClipboardSequenceNumber();
            var entries = new System.Collections.Generic.List<PictureIndexEntry>();
            try {
                Check(document.InlineShapes.Count == 2, "Original fixture has two inline pictures");
                for (int i = 1; i <= 2; i++) {
                    var picture = document.InlineShapes[i];
                    var source = PictureSource.Capture(picture.Range, true);
                    Check(source.DrawingId == (i == 1 ? "15" : "152"), "Correct original drawing identity " + i);
                    var bitmap = ImagePipeline.Decode(source.Read(Guid.NewGuid(), "fixture", true), CancellationToken.None);
                    Check(bitmap.PixelWidth == (i == 1 ? 320 : 1391) && bitmap.PixelHeight == (i == 1 ? 258 : 145), "Original image decoded at source dimensions " + i);
                    entries.Add(PictureIndexEntry.Create(picture.Range.Duplicate, true, null, i));
                    Check(entries[i - 1].Read(Guid.NewGuid()).GetBytes().SequenceEqual(source.Read(Guid.NewGuid(), "fixture", true).GetBytes()), "Index uses same image source " + i);
                    Reject(() => PictureSource.Capture(picture.Range, true, "wrong-instance"), "InstanceInvalid");
                    picture.Select();
                    window.GetPoint(out int x, out int y, out int width, out int height, picture.Range);
                    object hit = window.RangeFromPoint(x + width / 2, y + height / 2);
                    Check(PictureHitResolver.Resolve(window, app.Selection, hit, x + width / 2, y + height / 2)?.Range.Start == picture.Range.Start, "Real Word hit resolves picture " + i);
                    Check(PictureHitResolver.Resolve(window, app.Selection, picture, x + width / 2, y + height / 2)?.Inline == true, "Direct InlineShape hit supported " + i);
                    Check(PictureHitResolver.Resolve(window, app.Selection, picture.Range, x + width / 2, y + height / 2)?.Inline == true, "Range hit supported " + i);
                    Check(PictureHitResolver.Resolve(window, app.Selection, picture, x + width + 1, y + height / 2) == null, "Stale picture selection outside bounds rejected " + i);
                }
                Check(entries.Count == 2 && entries[0].DrawingId != entries[1].DrawingId, "Navigation retains both distinct instances");
                var second = document.InlineShapes[2];
                document.InlineShapes[1].Select();
                // Scroll to the second picture without replacing the old selection.
                window.ScrollIntoView(second.Range);
                window.GetPoint(out int sx, out int sy, out int sw, out int sh, second.Range);
                Check(PictureHitResolver.Resolve(window, app.Selection, second, sx + sw / 2, sy + sh / 2) == null, "Different old picture selection rejected");
            }
            finally {
                foreach (var entry in entries) {
                    entry.Dispose();
                }

                selection.Select();
                if (window.VerticalPercentScrolled != vertical) {
                    window.VerticalPercentScrolled = vertical;
                }

                if (window.HorizontalPercentScrolled != horizontal) {
                    window.HorizontalPercentScrolled = horizontal;
                }
            }
            var after = FixtureContent(document.WordOpenXML);
            Check(after == before && document.Saved == saved, "Fixture content and saved state unchanged (excluding generated IDs)");
            Check(GetClipboardSequenceNumber() == clipboard, "Fixture probe leaves clipboard unchanged");
            Check(app.Selection.Start == selection.Start && app.Selection.End == selection.End, "Fixture probe restores selection");
        }

        private static void DebugDocumentProbe() {
            var app = (WordInterop.Application)Marshal.GetActiveObject("Word.Application");
            var document = app.ActiveDocument;
            if (!string.Equals(document.FullName, System.IO.Path.Combine(System.IO.Directory.GetCurrentDirectory(), "artifacts", "debug.docx"), StringComparison.OrdinalIgnoreCase)) {
                throw new Exception("Expected workspace debug fixture.");
            }

            Console.WriteLine("Inline pictures=" + document.InlineShapes.Count);
            Console.WriteLine("Full drawings=" + DrawingSummary(document.WordOpenXML));
            foreach (WordInterop.InlineShape picture in document.InlineShapes) {
                var range = picture.Range;
                var xml = range.WordOpenXML;
                var package = XDocument.Parse(xml);
                XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
                XNamespace p = "http://schemas.microsoft.com/office/2006/xmlPackage";
                Console.WriteLine("Range=" + range.Start + ":" + range.End + " type=" + (int)picture.Type);
                Console.WriteLine("Range chars=" + string.Join(",", (range.Text ?? "").Select(c => ((int)c).ToString())));
                var paragraph = range.Duplicate;
                paragraph.Expand(WordInterop.WdUnits.wdParagraph);
                Console.WriteLine("Paragraph=" + paragraph.Start + ":" + paragraph.End + " drawings=" + DrawingSummary(paragraph.WordOpenXML));
                Console.WriteLine("Drawings=" + string.Join(",", package.Descendants().Where(e => e.Name == wp + "inline" || e.Name == wp + "anchor").Select(e => e.Name.LocalName + ":" + (string)e.Element(wp + "docPr")?.Attribute("id"))));
                Console.WriteLine("Parts=" + string.Join(",", package.Descendants(p + "part").Select(e => (string)e.Attribute(p + "name") + ":" + (string)e.Attribute(p + "contentType"))));
                try {
                    var snapshot = FlatOpcReader.Read(xml, Guid.NewGuid(), "probe", null, true);
                    var bitmap = ImagePipeline.Decode(snapshot, CancellationToken.None);
                    Console.WriteLine("Decoded=" + bitmap.PixelWidth + "x" + bitmap.PixelHeight);
                }
                catch (ImageReadException ex) { Console.WriteLine("ReadError=" + ex.Code); }
                Console.WriteLine("Drawing element types=" + string.Join(",", package.Descendants().Where(e => e.Name.LocalName == "drawing" || e.Name.LocalName == "pict" || e.Name.LocalName == "imagedata" || e.Name.LocalName == "shape").Select(e => e.Name.ToString())));
            }
        }
        private static string DrawingSummary(string xml) {
            XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            return string.Join(",", XDocument.Parse(xml).Descendants().Where(e => e.Name == wp + "inline" || e.Name == wp + "anchor").Select(e => e.Name.LocalName + ":" + (string)e.Element(wp + "docPr")?.Attribute("id")));
        }
    }
}