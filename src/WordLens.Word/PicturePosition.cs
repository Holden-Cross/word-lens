using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using Office = Microsoft.Office.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    // Runs only on Word's UI thread. Never selects, scrolls, exports XML or retains COM pictures.
    internal static class PicturePosition {
        internal static Rect? TryGet(WordInterop.Window window, WordInterop.Range range, bool inline, string drawingId) {
            WordInterop.InlineShapes inlines = null;
            WordInterop.InlineShape inlinePicture = null;
            WordInterop.ShapeRange shapes = null;
            WordInterop.Shape floatingPicture = null;
            WordInterop.Range hitAnchor = null;
            try {
                if (window == null || range == null || range.StoryType != WordInterop.WdStoryType.wdMainTextStory) {
                    return null;
                }
                var hwnd = new IntPtr(window.Hwnd);
                if (!IsWindowVisible(hwnd) || IsIconic(hwnd)) {
                    return null;
                }
                using (var dpi = new WindowDpiContext(hwnd)) {
                    object target;
                    if (inline) {
                        inlines = range.InlineShapes;
                        if (range.End - range.Start != 1 || inlines.Count != 1) {
                            return null;
                        }
                        inlinePicture = inlines[1];
                        if (!PictureHitResolver.IsPicture(inlinePicture)) {
                            return null;
                        }
                        // InlineShape/Range GetPoint includes line leading and descent. Word's
                        // hit-test Shape is a read-only inline proxy with the actual picture bounds.
                        window.GetPoint(out int lineLeft, out int lineTop, out int lineWidth, out int lineHeight, range);
                        if (lineWidth <= 0 || lineHeight <= 0) {
                            return null;
                        }
                        object hit = window.RangeFromPoint(lineLeft + lineWidth / 2, lineTop + lineHeight / 2);
                        floatingPicture = hit as WordInterop.Shape;
                        if (floatingPicture == null) {
                            Release(hit);
                            return null;
                        }
                        hitAnchor = floatingPicture.Anchor;
                        if (floatingPicture.WrapFormat.Type != WordInterop.WdWrapType.wdWrapInline ||
                            hitAnchor.Start != range.Start || hitAnchor.End != range.End ||
                            Math.Abs(floatingPicture.Rotation) > .01 || floatingPicture.HorizontalFlip != Office.MsoTriState.msoFalse ||
                            floatingPicture.VerticalFlip != Office.MsoTriState.msoFalse) {
                            return null;
                        }
                        target = floatingPicture;
                    }
                    else {
                        shapes = range.ShapeRange;
                        for (int i = 1; i <= shapes.Count; i++) {
                            var candidate = shapes[i];
                            if (candidate.ID.ToString(CultureInfo.InvariantCulture) == drawingId) {
                                floatingPicture = candidate;
                                break;
                            }
                            Release(candidate);
                        }
                        if (floatingPicture == null ||
                            (floatingPicture.Type != Office.MsoShapeType.msoPicture && floatingPicture.Type != Office.MsoShapeType.msoLinkedPicture) ||
                            Math.Abs(floatingPicture.Rotation) > .01 || floatingPicture.HorizontalFlip != Office.MsoTriState.msoFalse ||
                            floatingPicture.VerticalFlip != Office.MsoTriState.msoFalse) {
                            return null;
                        }
                        target = floatingPicture;
                    }
                    window.GetPoint(out int left, out int top, out int w, out int h, target);
                    if (w <= 0 || h <= 0) {
                        return null;
                    }
                    var bounds = new Rect(left, top, w, h);
                    // Use Word's measured bounds. DPI * Zoom.Percentage is only an estimate
                    // of its rendered scale and can reject fully visible pictures at 110%.
                    // Unavailable objects throw; the client-area check below rejects clipping.
                    bool visible = false;
                    EnumChildWindows(hwnd, (child, _) => {
                        var name = new StringBuilder(32);
                        GetClassName(child, name, name.Capacity);
                        if (name.ToString() == "_WwG" && IsWindowVisible(child) && GetClientRect(child, out NativeRect client)) {
                            var origin = new NativePoint();
                            if (ClientToScreen(child, ref origin)) {
                                var viewport = new Rect(origin.X, origin.Y, Math.Max(0, client.Right), Math.Max(0, client.Bottom));
                                DiagnosticLog.Write("PositionViewport=" + viewport);
                                if (viewport.Contains(bounds)) {
                                    visible = true;
                                }
                            }
                        }
                        return !visible;
                    }, IntPtr.Zero);
                    // Viewer transitions use physical pixels on their own STA, rather
                    // than the Word window's potentially virtualized coordinate space.
                    var physical = visible ? WindowDpiContext.ToPhysicalBounds(hwnd, left, top, w, h) : null;
                    DiagnosticLog.Write("PositionBounds=" + bounds + " Visible=" + visible + " Physical=" + physical);
                    return physical;
                }
            }
            catch (Exception ex) when (ex is COMException || ex is ArgumentException || ex is InvalidOperationException || ex is System.ComponentModel.Win32Exception) {
                DiagnosticLog.Write("PositionUnavailable=" + ex.GetType().Name + " HRESULT=" + ex.HResult.ToString("X8"));
                return null;
            }
            finally { Release(hitAnchor); Release(inlinePicture); Release(inlines); Release(floatingPicture); Release(shapes); }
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
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr hwnd);
    }
}