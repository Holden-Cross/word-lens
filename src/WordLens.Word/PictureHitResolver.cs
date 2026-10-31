using System.Globalization;
using Office = Microsoft.Office.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    internal sealed class PictureHit {
        public WordInterop.Range Range;
        public string DrawingId;
        public bool Inline;
        public System.Windows.Rect? ScreenBounds;
    }

    internal static class PictureHitResolver {
        internal static bool IsPicture(WordInterop.InlineShape picture) =>
            picture.Type == WordInterop.WdInlineShapeType.wdInlineShapePicture || picture.Type == WordInterop.WdInlineShapeType.wdInlineShapeLinkedPicture;

        private static PictureHit Reject(string reason) {
            DiagnosticLog.Write("HitRejected=" + reason);
            return null;
        }

        // The caller samples x/y and keeps this synchronous lookup in the source
        // HWND's DPI context, so Word's measured bounds use the same screen units.
        internal static PictureHit Resolve(WordInterop.Window window, WordInterop.Selection selected, object hit, int x, int y) {
            DiagnosticLog.Write("Hit shape=" + (hit is WordInterop.Shape) + " range=" + (hit is WordInterop.Range) + " inline=" + (hit is WordInterop.InlineShape));
            DiagnosticLog.Write("Selection type=" + (int)selected.Type + " start=" + selected.Start + " end=" + selected.End + " inline=" + selected.InlineShapes.Count);
            WordInterop.Range range;
            bool inline;
            string id = null;
            if (hit is WordInterop.Shape shape) {
                DiagnosticLog.Write("Shape type=" + (int)shape.Type + " ID=" + shape.ID + " anchor=" + shape.Anchor.Start + ":" + shape.Anchor.End + " story=" + (int)shape.Anchor.StoryType);
                if (shape.Type != Office.MsoShapeType.msoPicture && shape.Type != Office.MsoShapeType.msoLinkedPicture) {
                    return Reject("ShapeType");
                }

                if (shape.Anchor.StoryType != WordInterop.WdStoryType.wdMainTextStory) {
                    return Reject("Story");
                }

                if (selected.InlineShapes.Count == 1) {
                    var picture = selected.InlineShapes[1];
                    if (!IsPicture(picture)) {
                        return Reject("InlineType");
                    }

                    range = picture.Range;
                    if (shape.Anchor.Start != range.Start || shape.Anchor.End != range.End) {
                        return Reject("InlineAnchor");
                    }

                    inline = true;
                }
                else {
                    if (selected.ShapeRange.Count != 1 || selected.ShapeRange[1].ID != shape.ID) {
                        return Reject("ShapeIdentity");
                    }

                    range = shape.Anchor.Duplicate;
                    range.Expand(WordInterop.WdUnits.wdParagraph);
                    id = shape.ID.ToString(CultureInfo.InvariantCulture);
                    inline = false;
                }
            }
            else {
                WordInterop.InlineShape picture;
                if (hit is WordInterop.InlineShape direct) {
                    picture = direct;
                }
                else if (hit is WordInterop.Range hitRange) {
                    DiagnosticLog.Write("HitRange start=" + hitRange.Start + " end=" + hitRange.End + " story=" + (int)hitRange.StoryType + " inline=" + hitRange.InlineShapes.Count);
                    if (hitRange.StoryType != WordInterop.WdStoryType.wdMainTextStory || hitRange.InlineShapes.Count != 1) {
                        return Reject("RangePictureCount");
                    }

                    picture = hitRange.InlineShapes[1];
                }
                else {
                    return Reject("ObjectType");
                }

                if (!IsPicture(picture)) {
                    return Reject("InlineType");
                }

                range = picture.Range;
                if (selected.InlineShapes.Count != 1 || selected.InlineShapes[1].Range.Start != range.Start || selected.InlineShapes[1].Range.End != range.End) {
                    return Reject("InlineSelection");
                }

                inline = true;
            }
            if (range.StoryType != WordInterop.WdStoryType.wdMainTextStory) {
                return Reject("Story");
            }

            window.GetPoint(out int left, out int top, out int width, out int height, inline ? (object)range : hit);
            DiagnosticLog.Write("Bounds=" + left + "," + top + "," + width + "," + height + " Cursor=" + x + "," + y);
            if (width <= 0 || height <= 0 || x < left || y < top || x >= (long)left + width || y >= (long)top + height) {
                return Reject("Bounds");
            }

            return new PictureHit {
                Range = range,
                DrawingId = id,
                Inline = inline,
                ScreenBounds = PicturePosition.TryGet(window, range, inline, id)
            };
        }
    }
}