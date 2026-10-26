using System;

namespace WordLens.Core {
    // Coordinates and scale are physical pixels; the WPF adapter converts DIP at its boundary.
    public sealed class PreviewState {
        public double Scale { get; private set; } = 1;
        public int Rotation {
            get; private set;
        }
        public double X {
            get; private set;
        }
        public double Y {
            get; private set;
        }
        public bool IsFit {
            get; private set;
        }
        public double Width {
            get; private set;
        }
        public double Height {
            get; private set;
        }
        public double ViewWidth {
            get; private set;
        }
        public double ViewHeight {
            get; private set;
        }
        public bool CanZoomIn => Scale < 16 || Scale < .01;
        public bool CanZoomOut => Scale > .01 || Scale > 16;
        private double RotatedWidth => Rotation % 180 == 0 ? Width : Height;
        private double RotatedHeight => Rotation % 180 == 0 ? Height : Width;
        private double FitScale => Math.Min(.9 * ViewWidth / RotatedWidth, .9 * ViewHeight / RotatedHeight);
        public void Reset(double width, double height, double viewWidth, double viewHeight) {
            Width = width;
            Height = height;
            ViewWidth = viewWidth;
            ViewHeight = viewHeight;
            Rotation = 0;
            X = Y = 0;
            Scale = Math.Min(1, FitScale);
            IsFit = FitScale <= 1;
        }
        public void Resize(double width, double height) {
            ViewWidth = width;
            ViewHeight = height;
            if (Width <= 0 || Height <= 0 || width <= 0 || height <= 0) {
                return;
            }

            if (IsFit) {
                Fit();
            }
            else {
                Constrain();
            }
        }
        public void Fit() {
            Scale = FitScale;
            X = Y = 0;
            IsFit = true;
        }
        public void ActualSize() {
            Scale = 1;
            X = Y = 0;
            IsFit = false;
            Constrain();
        }
        public void Zoom(double steps, double anchorX, double anchorY) {
            double next = Scale < .01 ? .01 : Scale > 16 ? 16 : Math.Max(.01, Math.Min(16, Scale * Math.Pow(1.2, steps)));
            double ratio = next / Scale;
            X = anchorX - (anchorX - X) * ratio;
            Y = anchorY - (anchorY - Y) * ratio;
            Scale = next;
            IsFit = false;
            Constrain();
        }
        public void Pan(double x, double y) {
            X += x;
            Y += y;
            Constrain();
        }
        public void Rotate(int direction) {
            Rotation = (Rotation + direction * 90 + 360) % 360;
            if (IsFit) {
                Fit();
            }
            else {
                Constrain();
            }
        }
        private void Constrain() {
            // Keep a small, usable strip visible, including when the picture is smaller than the viewport.
            double boundX = Math.Max(0, (ViewWidth + RotatedWidth * Scale) / 2 - Math.Min(24, RotatedWidth * Scale / 2));
            double boundY = Math.Max(0, (ViewHeight + RotatedHeight * Scale) / 2 - Math.Min(24, RotatedHeight * Scale / 2));
            X = Math.Max(-boundX, Math.Min(boundX, X));
            Y = Math.Max(-boundY, Math.Min(boundY, Y));
        }
    }
}