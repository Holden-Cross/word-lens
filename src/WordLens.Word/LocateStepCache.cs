using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Word {
    internal sealed class LocateStepCache {
        private readonly Dictionary<Tuple<IntPtr, int, int, uint>, double> steps = new Dictionary<Tuple<IntPtr, int, int, uint>, double>();
        internal Tuple<IntPtr, int, int, uint> Key(WordInterop.Window window) =>
            Tuple.Create(new IntPtr(window.Hwnd), window.ActivePane.Index, window.View.Zoom.Percentage, GetDpiForWindow(new IntPtr(window.Hwnd)));
        internal bool TryGet(Tuple<IntPtr, int, int, uint> key, out double pixels) => steps.TryGetValue(key, out pixels);
        internal void Set(Tuple<IntPtr, int, int, uint> key, double pixels) {
            if (steps.Count >= 64) {
                steps.Clear();
            }
            steps[key] = pixels;
        }
        internal void Clear() => steps.Clear();
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hwnd);
    }
}