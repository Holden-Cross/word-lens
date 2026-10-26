using System;

namespace WordLens.Core {
    public sealed class ImageSnapshot {
        private readonly byte[] bytes;
        public Guid SessionId {
            get;
        }
        public string InstanceId {
            get;
        }
        public string ContentType {
            get;
        }
        public Crop Crop {
            get;
        }
        // Presentation metadata only; decoding/export deliberately ignore Word's transforms.
        public bool CanAnimateFromWord {
            get;
        }
        public byte[] GetBytes() => (byte[])bytes.Clone();
        public ImageSnapshot(Guid sessionId, string instanceId, byte[] bytes, string contentType, Crop crop)
            : this(sessionId, instanceId, bytes, contentType, crop, true) { }
        public ImageSnapshot(Guid sessionId, string instanceId, byte[] bytes, string contentType, Crop crop, bool canAnimateFromWord) {
            SessionId = sessionId;
            InstanceId = instanceId;
            this.bytes = (byte[])bytes.Clone();
            ContentType = contentType;
            Crop = crop;
            CanAnimateFromWord = canAnimateFromWord;
        }
    }

    public sealed class ImageReadException : Exception {
        public string Code {
            get;
        }
        public ImageReadException(string code) : base(code) { Code = code; }
    }

    public sealed class Crop {
        public static readonly Crop None = new Crop(0, 0, 0, 0);
        public int Left {
            get;
        }
        public int Top {
            get;
        }
        public int Right {
            get;
        }
        public int Bottom {
            get;
        }
        public Crop(int left, int top, int right, int bottom) {
            if (left < 0 || top < 0 || right < 0 || bottom < 0 ||
                (long)left + right >= 100000 || (long)top + bottom >= 100000) {
                throw new ImageReadException("UnsupportedCrop");
            }

            Left = left;
            Top = top;
            Right = right;
            Bottom = bottom;
        }
        public PixelRegion ToPixels(int width, int height) {
            if (width <= 0 || height <= 0) {
                throw new ImageReadException("InvalidSize");
            }
            // Keep only complete pixels inside the crop; Word's quantized percentages
            // must not bring back a column or row from the discarded area.
            int x = (int)(((long)width * Left + 99999) / 100000);
            int y = (int)(((long)height * Top + 99999) / 100000);
            int endX = (int)((long)width * (100000 - Right) / 100000);
            int endY = (int)((long)height * (100000 - Bottom) / 100000);
            if (endX <= x || endY <= y) {
                throw new ImageReadException("UnsupportedCrop");
            }

            return new PixelRegion(x, y, endX - x, endY - y);
        }
    }
    public struct PixelRegion {
        public int X, Y, Width, Height;
        public PixelRegion(int x, int y, int width, int height) {
            X = x;
            Y = y;
            Width = width;
            Height = height;
        }
    }
}