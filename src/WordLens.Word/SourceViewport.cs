using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    // Content anchors survive background pagination; scroll percentages do not.
    internal static class SourceViewport {
        internal static bool RestorePicture(WordInterop.Window window, WordInterop.Range range, bool inline, string drawingId) {
            object target = null;
            WordInterop.InlineShapes inlines = null;
            WordInterop.ShapeRange shapes = null;
            try {
                if (range == null || range.StoryType != WordInterop.WdStoryType.wdMainTextStory) {
                    return false;
                }
                if (inline) {
                    inlines = range.InlineShapes;
                    if (range.End - range.Start != 1 || inlines.Count != 1) {
                        return false;
                    }
                    var picture = inlines[1];
                    target = picture;
                    if (!PictureHitResolver.IsPicture(picture)) {
                        return false;
                    }
                }
                else {
                    shapes = range.ShapeRange;
                    for (int i = 1; i <= shapes.Count; i++) {
                        var shape = shapes[i];
                        if (shape.ID.ToString(CultureInfo.InvariantCulture) == drawingId) {
                            target = shape;
                            break;
                        }
                        Release(shape);
                    }
                    if (target == null) {
                        return false;
                    }
                }
                object viewportTarget = inline ? (object)range : target;
                if (!IsVisible(window, viewportTarget)) {
                    window.ScrollIntoView(viewportTarget, true);
                }
                return true;
            }
            catch (COMException) { return false; }
            catch (ArgumentException) { return false; }
            finally { Release(target); Release(inlines); Release(shapes); }
        }

        internal static void RestoreSelection(WordInterop.Window window, WordInterop.Range range) {
            if (range != null && range.Start >= 0 && range.End >= range.Start) {
                EnsureVisible(window, range);
            }
        }

        private static void EnsureVisible(WordInterop.Window window, object target) {
            if (!IsVisible(window, target)) {
                window.ScrollIntoView(target, true);
            }
        }

        // Unlike animation geometry, partial visibility, rotation and flipping are allowed.
        internal static bool IsVisible(WordInterop.Window window, object target) {
            Rect bounds;
            try {
                window.GetPoint(out int left, out int top, out int width, out int height, target);
                bounds = new Rect(left, top, Math.Max(1, width), Math.Max(1, height));
            }
            catch (COMException) { return false; } // Word cannot measure an offscreen target.
            bool visible = false;
            EnumChildWindows(new IntPtr(window.Hwnd), (child, _) => {
                var name = new StringBuilder(32);
                GetClassName(child, name, name.Capacity);
                if (name.ToString() == "_WwG" && IsWindowVisible(child) && GetClientRect(child, out NativeRect client)) {
                    var origin = new NativePoint();
                    if (ClientToScreen(child, ref origin)) {
                        var viewport = new Rect(origin.X, origin.Y, Math.Max(0, client.Right), Math.Max(0, client.Bottom));
                        var intersection = Rect.Intersect(viewport, bounds);
                        visible = !intersection.IsEmpty && intersection.Width > 0 && intersection.Height > 0 &&
                            (target is WordInterop.Shape || MatchesHit(window, (WordInterop.Range)target,
                                (int)(intersection.Left + intersection.Width / 2), (int)(intersection.Top + intersection.Height / 2)));
                    }
                }
                return !visible;
            }, IntPtr.Zero);
            return visible;
        }

        private static bool MatchesHit(WordInterop.Window window, WordInterop.Range range, int x, int y) {
            object hit = null;
            WordInterop.Range hitRange = null;
            try {
                // GetPoint can return cached coordinates after Word scrolls behind an overlay.
                hit = window.RangeFromPoint(x, y);
                if (hit is WordInterop.Shape picture) {
                    hitRange = picture.Anchor;
                }
                else if (hit is WordInterop.InlineShape inline) {
                    hitRange = inline.Range;
                }
                else if (hit is WordInterop.Range text) {
                    hitRange = text.Duplicate;
                }
                return hitRange != null && hitRange.StoryType == range.StoryType &&
                    hitRange.Start <= range.End && hitRange.End >= range.Start;
            }
            catch (COMException) { return false; }
            finally { Release(hitRange); Release(hit); }
        }

        private static void Release(object value) {
            if (value != null && Marshal.IsComObject(value)) {
                Marshal.ReleaseComObject(value);
            }
        }
        private delegate bool EnumWindow(IntPtr hwnd, IntPtr parameter);
        [StructLayout(LayoutKind.Sequential)]
        private struct NativeRect {
            public int Left, Top, Right, Bottom;
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct NativePoint {
            public int X, Y;
        }
        [DllImport("user32.dll")] private static extern bool EnumChildWindows(IntPtr hwnd, EnumWindow callback, IntPtr parameter);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hwnd, StringBuilder name, int capacity);
        [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr hwnd, out NativeRect rect);
        [DllImport("user32.dll")] private static extern bool ClientToScreen(IntPtr hwnd, ref NativePoint point);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
    }
}