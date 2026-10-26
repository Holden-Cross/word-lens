using System;
using System.Windows;

namespace WordLens.Viewer {
    internal static class TransitionGeometry {
        // All input rectangles are screen physical pixels. The returned center is local DIP.
        internal static bool TryMap(Rect target, Rect viewport, double width, double height,
            double dpiX, double dpiY, out Point center, out double scale) {
            center = default(Point);
            scale = 1;
            if (!Valid(target) || !Valid(viewport) || width <= 0 || height <= 0 ||
                !Finite(width) || !Finite(height) || !Finite(dpiX) || !Finite(dpiY) || dpiX <= 0 || dpiY <= 0 ||
                !viewport.Contains(target)) {
                return false;
            }
            scale = Math.Min(target.Width / width, target.Height / height);
            // Permit only screen rounding, never stretch the preview to match Word's layout.
            if (target.Width - width * scale > 2 || target.Height - height * scale > 2) {
                return false;
            }
            center = new Point((target.Left + target.Width / 2 - viewport.Left) / dpiX,
                (target.Top + target.Height / 2 - viewport.Top) / dpiY);
            return true;
        }
        private static bool Valid(Rect rect) => !rect.IsEmpty && rect.Width > 0 && rect.Height > 0 &&
            Finite(rect.X) && Finite(rect.Y) && Finite(rect.Width) && Finite(rect.Height) && Finite(rect.Right) && Finite(rect.Bottom);
        private static bool Finite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);
    }
}