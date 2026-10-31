using System;
using System.Runtime.InteropServices;

namespace WordLens.Word {
    // Observe real input without consuming it. COM selection/scrolling does not
    // generate these hooks, so a user can interrupt an animation immediately.
    internal sealed class LocateInput : IDisposable {
        private readonly Hook mouse, keyboard;
        private readonly IntPtr mouseHook, keyboardHook;
        private readonly IntPtr root;
        internal static IntPtr Foreground => GetForegroundWindow();
        internal LocateInput(IntPtr source, Action cancel) {
            root = GetAncestor(source, 2);
            mouse = (code, message, data) => {
                int value = message.ToInt32();
                if (code >= 0 && GetForegroundWindow() == root &&
                    (value == 0x201 || value == 0x204 || value == 0x207 || value == 0x20a || value == 0x20e)) {
                    cancel();
                }
                return CallNextHookEx(IntPtr.Zero, code, message, data);
            };
            keyboard = (code, message, data) => {
                if (code >= 0 && GetForegroundWindow() == root && (message.ToInt32() == 0x100 || message.ToInt32() == 0x104)) {
                    cancel();
                }
                return CallNextHookEx(IntPtr.Zero, code, message, data);
            };
            mouseHook = SetWindowsHookEx(14, mouse, GetModuleHandle(null), 0);
            keyboardHook = SetWindowsHookEx(13, keyboard, GetModuleHandle(null), 0);
        }
        public void Dispose() {
            if (mouseHook != IntPtr.Zero) {
                UnhookWindowsHookEx(mouseHook);
            }
            if (keyboardHook != IntPtr.Zero) {
                UnhookWindowsHookEx(keyboardHook);
            }
            GC.KeepAlive(mouse);
            GC.KeepAlive(keyboard);
        }
        private delegate IntPtr Hook(int code, IntPtr message, IntPtr data);
        [DllImport("user32.dll")] private static extern IntPtr SetWindowsHookEx(int id, Hook callback, IntPtr module, uint thread);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr message, IntPtr data);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr GetModuleHandle(string module);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
    }
}