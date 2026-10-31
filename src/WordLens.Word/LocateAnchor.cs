using System;
using System.Runtime.InteropServices;
using System.Windows;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    // Captured while the image is loaded, not when Locate is clicked. Never pass
    // these live objects off Word's STA or reacquire a replacement by position.
    internal sealed class LocateAnchor : IDisposable {
        private WordInterop.Range range;
        private object picture;
        private readonly bool inline;
        private readonly string drawingId;
        private LocateAnchor(WordInterop.Range range, object picture, bool inline, string drawingId) {
            this.range = range;
            this.picture = picture;
            this.inline = inline;
            this.drawingId = drawingId;
        }
        internal static LocateAnchor Capture(PictureIndexEntry entry) {
            var picture = SourceViewport.ResolvePicture(entry.Range, entry.Inline, entry.DrawingId);
            if (picture == null) {
                return null;
            }
            try {
                return new LocateAnchor(entry.Range.Duplicate, picture, entry.Inline, entry.DrawingId);
            }
            catch { Release(picture); throw; }
        }
        internal bool IsAlive() {
            WordInterop.Range live = null;
            try {
                if (range == null || picture == null || range.StoryType != WordInterop.WdStoryType.wdMainTextStory) {
                    return false;
                }
                if (inline) {
                    var item = (WordInterop.InlineShape)picture;
                    if (!PictureHitResolver.IsPicture(item) || range.End - range.Start != 1) {
                        return false;
                    }
                    live = item.Range;
                }
                else {
                    var item = (WordInterop.Shape)picture;
                    if (item.ID.ToString(System.Globalization.CultureInfo.InvariantCulture) != drawingId) {
                        return false;
                    }
                    live = item.Anchor;
                }
                return live.StoryType == range.StoryType && live.Start >= range.Start && live.Start < range.End;
            }
            catch (Exception ex) when (ex is COMException || ex is InvalidCastException) { return false; }
            finally { Release(live); }
        }
        internal Rect Bounds(WordInterop.Window window) {
            window.GetPoint(out int x, out int y, out int width, out int height, inline ? (object)range : picture);
            return new Rect(x, y, Math.Max(1, width), Math.Max(1, height));
        }
        internal bool MayBeVisible(WordInterop.Window window, Rect viewport) {
            // Asking GetPoint about an offscreen object can itself make Word lay
            // out a large document. Compare against hit tests of the current view first.
            int first = int.MaxValue, last = -1;
            foreach (double fraction in new[] { .05, .5, .95 }) {
                object hit = null;
                WordInterop.Range at = null;
                try {
                    hit = window.RangeFromPoint((int)(viewport.Left + viewport.Width / 2), (int)(viewport.Top + viewport.Height * fraction));
                    if (hit is WordInterop.Range text) {
                        at = text.Duplicate;
                    }
                    else if (hit is WordInterop.Shape shape) {
                        at = shape.Anchor;
                    }
                    else if (hit is WordInterop.InlineShape item) {
                        at = item.Range;
                    }
                    if (at != null && at.StoryType == WordInterop.WdStoryType.wdMainTextStory) {
                        first = Math.Min(first, at.Start);
                        last = Math.Max(last, at.End);
                    }
                }
                catch (COMException) { }
                finally { Release(at); Release(hit); }
            }
            return range.Start >= first && range.Start <= last;
        }
        internal void Show(WordInterop.Window window) => window.ScrollIntoView(inline ? (object)range : picture, true);
        internal void Select() {
            if (inline) {
                range.Select();
            }
            else {
                ((WordInterop.Shape)picture).Select();
            }
        }
        public void Dispose() {
            Release(picture);
            Release(range);
            picture = null;
            range = null;
        }
        private static void Release(object value) {
            if (value != null && Marshal.IsComObject(value)) {
                Marshal.ReleaseComObject(value);
            }
        }
    }
}