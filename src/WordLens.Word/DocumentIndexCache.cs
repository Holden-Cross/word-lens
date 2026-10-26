using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Threading;
using System.Threading.Tasks;
using WordLens.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    // Only scalar index data survives a preview session. Never owns tracking ranges.
    internal sealed class DocumentIndexCache {
        internal sealed class Item {
            internal int Start, End, Position, Order;
            internal bool Inline;
            internal string DrawingId;
        }
        internal string Path, Fingerprint;
        internal Item[] Items;
        // Null denotes a complete index. Progress contains scalars only, never live ranges.
        internal PictureIndexBuilder.Progress Pending;

        internal static string SavedPath(WordInterop.Document document) {
            try {
                return document.Saved && !string.IsNullOrEmpty(document.Path)
                    ? System.IO.Path.GetFullPath(document.FullName) : null;
            }
            catch { return null; }
        }

        internal static Task<string> HashFile(string path, CancellationToken token) => Task.Run(() => {
            try {
                token.ThrowIfCancellationRequested();
                var before = new FileInfo(path);
                long length = before.Length;
                DateTime modified = before.LastWriteTimeUtc;
                using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                using (var sha = SHA256.Create()) {
                    var buffer = new byte[81920];
                    int count;
                    while ((count = stream.Read(buffer, 0, buffer.Length)) > 0) {
                        token.ThrowIfCancellationRequested();
                        sha.TransformBlock(buffer, 0, count, buffer, 0);
                    }
                    sha.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
                    token.ThrowIfCancellationRequested();
                    var after = new FileInfo(path);
                    if (after.Length != length || after.LastWriteTimeUtc != modified) {
                        return null;
                    }
                    return Convert.ToBase64String(sha.Hash);
                }
            }
            catch (IOException) { return null; }
            catch (UnauthorizedAccessException) { return null; }
            catch (System.Security.SecurityException) { return null; }
        }, token);

        internal static DocumentIndexCache Capture(string path, string fingerprint, IEnumerable<PictureIndexEntry> entries) =>
            new DocumentIndexCache {
                Path = path,
                Fingerprint = fingerprint,
                Items = entries.Select(CaptureItem).ToArray()
            };

        internal static Item CaptureItem(PictureIndexEntry entry) => new Item {
            Start = entry.Range.Start,
            End = entry.Range.End,
            Position = entry.Position,
            Order = entry.Order,
            Inline = entry.Inline,
            DrawingId = entry.DrawingId
        };

        private static bool SingleInline(WordInterop.Range range) {
            WordInterop.InlineShapes shapes = null;
            try {
                shapes = range.InlineShapes;
                return shapes.Count == 1;
            }
            finally { if (shapes != null && Marshal.IsComObject(shapes)) { Marshal.ReleaseComObject(shapes); } }
        }

        internal List<PictureIndexEntry> Restore(WordInterop.Document document, PictureIndexEntry clicked, CancellationToken token) {
            var result = new List<PictureIndexEntry>();
            try {
                if (Pending == null && !Items.Any(i => i.Inline == clicked.Inline &&
                    (i.Inline ? i.Start == clicked.Range.Start : i.DrawingId == clicked.DrawingId))) {
                    throw new ImageReadException("InstanceInvalid");
                }
                foreach (var item in Items) {
                    token.ThrowIfCancellationRequested();
                    var entry = new PictureIndexEntry {
                        Inline = item.Inline,
                        DrawingId = item.DrawingId,
                        Position = item.Position,
                        Order = item.Order
                    };
                    result.Add(entry);
                    entry.Range = document.Range(item.Start, item.End);
                    if (entry.Range.Start != item.Start || entry.Range.End != item.End ||
                        entry.Range.StoryType != WordInterop.WdStoryType.wdMainTextStory ||
                        (item.Inline && (item.End - item.Start != 1 || !SingleInline(entry.Range)))) {
                        throw new ImageReadException("InstanceInvalid");
                    }
                }
                return result;
            }
            catch {
                foreach (var entry in result) {
                    entry.Dispose();
                }
                throw;
            }
        }
    }
}