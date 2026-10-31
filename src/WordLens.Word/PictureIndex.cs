using System;
using WordLens.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    // Retains tracking ranges, not picture COM objects or image data. All methods run on Word's UI thread.
    internal sealed class PictureIndexEntry : IDisposable {
        public WordInterop.Range Range;
        public string DrawingId;
        public bool Inline;
        public int Position, Order;
        internal System.Windows.Rect? TryGetScreenBounds(WordInterop.Window window) => PicturePosition.TryGet(window, Range, Inline, DrawingId);
        public ImageSnapshot Read(Guid session, System.Threading.CancellationToken token = default) {
            token.ThrowIfCancellationRequested();
            try {
                if (Range == null || Range.StoryType != WordInterop.WdStoryType.wdMainTextStory) {
                    throw new ImageReadException("InstanceInvalid");
                }

                if (Inline && (Range.End - Range.Start != 1 || Range.InlineShapes.Count != 1)) {
                    throw new ImageReadException("InstanceInvalid");
                }

                return PictureSource.Capture(Range, Inline, DrawingId, token).Read(session, DrawingId, Inline);
            }
            catch (System.Runtime.InteropServices.COMException) { throw new ImageReadException("InstanceInvalid"); }
        }
        public void Dispose() {
            if (Range != null && System.Runtime.InteropServices.Marshal.IsComObject(Range)) {
                System.Runtime.InteropServices.Marshal.ReleaseComObject(Range);
            }

            Range = null;
        }
        public static PictureIndexEntry Create(WordInterop.Range range, bool inline, string id, int order) =>
            CreateWithReader(range, inline, id, order, null);

        internal static PictureIndexEntry CreateWithReader(WordInterop.Range range, bool inline, string id, int order, RangeXmlReader readXml) {
            try {
                var source = PictureSource.CaptureWithReader(range, inline, id, readXml);
                id = source.DrawingId;
                try {
                    source.Read(Guid.Empty, id, inline, true);
                }
                catch (ImageReadException ex) when (ex.Code == "MissingCachedImage") { }
                return new PictureIndexEntry { Range = range, Inline = inline, DrawingId = id, Position = range.Start, Order = order };
            }
            catch {
                if (System.Runtime.InteropServices.Marshal.IsComObject(range)) {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(range);
                }

                throw;
            }
        }
    }
}