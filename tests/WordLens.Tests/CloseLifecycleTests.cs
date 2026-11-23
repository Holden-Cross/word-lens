using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void CloseLifecycleTests() {
            foreach (string mode in new[] { "return", "fade", "disabled", "entrance", "forced", "escape", "alt-f4", "loading", "unshown" }) {
                var window = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en")) { AnimationOverride = mode != "disabled" };
                var order = new List<string>();
                IntPtr handle = IntPtr.Zero;
                window.ClosingStarted += () => order.Add("start");
                window.BeforeFinalClose += () => {
                    Check(mode == "unshown" || CloseIsWindow(handle), "Final-close notification precedes HWND destruction: " + mode);
                    order.Add("before");
                };
                window.Closed += (s, e) => order.Add("closed");
                try {
                    if (mode != "unshown") {
                        window.Show();
                        window.UpdateLayout();
                        handle = new WindowInteropHelper(window).Handle;
                        if (mode != "loading") {
                            window.SetImage(TransitionBitmap());
                            window.UpdateLayout();
                            if (mode != "entrance") {
                                WaitUntil(() => TransitionField<bool>(window, "presentationSettled"));
                            }
                        }
                    }
                    if (mode == "return") {
                        window.CloseTargetRequested = () => TransitionSource();
                    }
                    if (mode == "escape") {
                        var key = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window), 0, Key.Escape) {
                            RoutedEvent = Keyboard.PreviewKeyDownEvent
                        };
                        typeof(ViewerWindow).GetMethod("HandleKey", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance)
                            .Invoke(window, new object[] { key, ModifierKeys.None });
                    }
                    else if (mode == "alt-f4") {
                        // Alt+F4 reaches the HWND as WM_SYSCOMMAND/SC_CLOSE.
                        CloseSendMessage(handle, 0x0112, new IntPtr(0xF060), IntPtr.Zero);
                    }
                    else if (mode == "forced") {
                        window.Close();
                        window.CloseImmediately();
                    }
                    else {
                        FindCloseOrClose(window, mode);
                    }
                    if (mode != "forced" && mode != "disabled" && mode != "unshown") {
                        Check(string.Join(",", order) == "start", "Animation keeps final-close notification pending: " + mode);
                        window.Close(); // A second request must not release the owner early.
                        Check(string.Join(",", order) == "start", "Repeated request stays pending: " + mode);
                    }
                    if (mode == "forced" || mode == "entrance") {
                        PumpViewer(500); // Let an interrupted animation's callbacks run.
                    }
                    else {
                        WaitUntil(() => order.Contains("closed"));
                    }
                    Check(string.Join(",", order) == "start,before,closed" && !window.IsVisible,
                        "Close lifecycle exactly once: " + mode);
                    window.CloseImmediately();
                    Check(order.Count == 3, "Closed window does not notify again: " + mode);
                }
                finally { window.CloseImmediately(); }
            }
            // A later Closing handler may cancel even the no-animation path. No owner handoff yet.
            var cancelled = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en")) { AnimationOverride = false };
            int notifications = 0;
            System.ComponentModel.CancelEventHandler cancel = (s, e) => e.Cancel = true;
            try {
                cancelled.BeforeFinalClose += () => notifications++;
                cancelled.Show();
                cancelled.Closing += cancel;
                cancelled.Close();
                Check(notifications == 0 && cancelled.IsVisible, "Cancelled final Closing does not notify");
                cancelled.Closing -= cancel;
                cancelled.CloseImmediately();
                Check(notifications == 1 && !cancelled.IsVisible, "Retry after cancellation notifies once");
            }
            finally { cancelled.Closing -= cancel; cancelled.CloseImmediately(); }
        }
        private static void FindCloseOrClose(ViewerWindow window, string mode) {
            if (mode == "fade") {
                FindVisual<Button>(window, "CloseButton").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
            }
            else {
                window.Close();
            }
        }
        [DllImport("user32.dll", EntryPoint = "IsWindow")]
        private static extern bool CloseIsWindow(IntPtr hwnd);
        [DllImport("user32.dll", EntryPoint = "SendMessageW")]
        private static extern IntPtr CloseSendMessage(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam);

        // Event recording, rather than polling, catches even a brief intermediate activation.
        private sealed class CloseForegroundTrace : IDisposable {
            private readonly ForegroundCallback callback;
            private readonly IntPtr hook;
            internal readonly List<IntPtr> Windows = new List<IntPtr>();
            internal readonly List<string> Details = new List<string>();
            internal CloseForegroundTrace() {
                callback = (h, ev, hwnd, obj, child, thread, time) => {
                    Windows.Add(hwnd);
                    var className = new System.Text.StringBuilder(256);
                    CloseGetClassName(hwnd, className, className.Capacity);
                    Details.Add(hwnd + ":" + className);
                };
                hook = CloseSetWinEventHook(3, 3, IntPtr.Zero, callback, 0, 0, 0);
                if (hook == IntPtr.Zero) {
                    throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
                }
            }
            public void Dispose() {
                CloseUnhookWinEvent(hook);
                GC.KeepAlive(callback);
            }
        }
        [DllImport("user32.dll", EntryPoint = "GetClassNameW", CharSet = CharSet.Unicode)]
        private static extern int CloseGetClassName(IntPtr hwnd, System.Text.StringBuilder className, int capacity);
        private delegate void ForegroundCallback(IntPtr hook, uint ev, IntPtr hwnd, int obj, int child, uint thread, uint time);
        [DllImport("user32.dll", EntryPoint = "SetWinEventHook", SetLastError = true)]
        private static extern IntPtr CloseSetWinEventHook(uint min, uint max, IntPtr module, ForegroundCallback callback, uint process, uint thread, uint flags);
        [DllImport("user32.dll", EntryPoint = "UnhookWinEvent")]
        private static extern bool CloseUnhookWinEvent(IntPtr hook);
        [DllImport("user32.dll", EntryPoint = "GetForegroundWindow")]
        private static extern IntPtr CloseForegroundWindow();
        [DllImport("user32.dll", EntryPoint = "SetForegroundWindow")]
        private static extern bool CloseSetForegroundWindow(IntPtr hwnd);
    }
}