using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Resources;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using WordLens.Core;

namespace WordLens.Viewer {
    internal enum ViewerWarmupStatus {
        Disabled, Completed, Canceled, Failed
    }

    internal sealed class ViewerWarmupResult {
        internal ViewerWarmupStatus Status {
            get;
        }
        internal double Milliseconds {
            get;
        }
        internal string ErrorType {
            get;
        }
        internal string[] Stages {
            get;
        }
        internal ViewerWarmupResult(ViewerWarmupStatus status, double milliseconds, string errorType, string[] stages) {
            Status = status;
            Milliseconds = milliseconds;
            ErrorType = errorType;
            Stages = stages;
        }
    }

    internal static class ViewerWarmup {
        // Tiny synthetic samples, unrelated to any Word document. Decode through the real pipeline.
        private static readonly string[] Samples = {
            "iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAAJcEhZcwAADsMAAA7DAcdvqGQAAAAQSURBVBhXY0jp2fKfARkAACf0AqRvXSbYAAAAAElFTkSuQmCC",
            "/9j/4AAQSkZJRgABAQEAYABgAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wAARCAACAAIDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD8r7y8n1C7nurqeS5uZ3aWWaZy7yOxyzMx5JJJJJoooqpfEyY/Cj//2Q==",
            "Qk1GAAAAAAAAADYAAAAoAAAAAgAAAAIAAAABACAAAAAAAAAAAADEDgAAxA4AAAAAAAAAAAAAAAAAAAAAAAC0jGT/AAAAAA=="
        };

        internal static async Task RunAsync(Dispatcher dispatcher, CancellationToken token, Action<string> measured,
            Action<string, ViewerWindow> inspect = null) {
            var stages = new List<string>();
            async Task Ui(string name, Action action) {
                token.ThrowIfCancellationRequested();
                await dispatcher.InvokeAsync(() => {
                    token.ThrowIfCancellationRequested();
                    var clock = Stopwatch.StartNew();
                    // Dispatcher/native callbacks can carry the DPI context of
                    // WPF's hidden message window instead of the STA default.
                    using (var dpi = new ViewerDpi()) {
                        action();
                    }
                    stages.Add(name + " Ms=" + clock.Elapsed.TotalMilliseconds.ToString("F1", CultureInfo.InvariantCulture));
                }, DispatcherPriority.ApplicationIdle, token).Task.ConfigureAwait(false);
            }
            ViewerWindow window = null;
            try {
                foreach (string resource in typeof(TablerIcons).Assembly.GetManifestResourceNames()
                    .Where(name => name.StartsWith("WordLens.Viewer.Assets.Icons.", StringComparison.Ordinal) && name.EndsWith(".svg", StringComparison.Ordinal))) {
                    string icon = resource.Substring("WordLens.Viewer.Assets.Icons.".Length);
                    icon = icon.Substring(0, icon.Length - 4);
                    await Ui("Icon:" + icon, () => TablerIcons.Create(icon, 16)).ConfigureAwait(false);
                }
                await Ui("Cursors", () => { _ = GrabCursors.Grab; _ = GrabCursors.Grabbing; }).ConfigureAwait(false);
                await Ui("Languages", () => {
                    var resources = new ResourceManager("WordLens.Viewer.Strings", typeof(ViewerWindow).Assembly);
                    resources.GetResourceSet(CultureInfo.GetCultureInfo("en"), true, true);
                    resources.GetResourceSet(CultureInfo.GetCultureInfo("zh-CN"), true, true);
                }).ConfigureAwait(false);
                var decodeClock = Stopwatch.StartNew();
                BitmapSource bitmap = await Task.Run(() => {
                    BitmapSource result = null;
                    string[] types = { "image/png", "image/jpeg", "image/bmp" };
                    for (int i = 0; i < Samples.Length; i++) {
                        token.ThrowIfCancellationRequested();
                        result = ImagePipeline.Decode(new ImageSnapshot(Guid.Empty, "warmup", Convert.FromBase64String(Samples[i]), types[i], Crop.None), token);
                    }
                    return result;
                }, token).ConfigureAwait(false);
                stages.Add("Codecs Ms=" + decodeClock.Elapsed.TotalMilliseconds.ToString("F1", CultureInfo.InvariantCulture));
                await Ui("WindowConstructed", () => {
                    window = new ViewerWindow(IntPtr.Zero, CultureInfo.InstalledUICulture, null) { AnimationOverride = false };
                    inspect?.Invoke("Constructed", window);
                }).ConfigureAwait(false);
                await Ui("Layout", () => { window.PrepareWarmupLayout(bitmap); inspect?.Invoke("Layout", window); }).ConfigureAwait(false);
                await Ui("Render", () => { window.RenderWarmupContent(); inspect?.Invoke("Rendered", window); }).ConfigureAwait(false);
            }
            finally {
                if (window != null) {
                    // Cleanup must run even when cancellation aborted the next idle stage.
                    await dispatcher.InvokeAsync(() => {
                        using (var dpi = new ViewerDpi()) {
                            window.ReleaseSessionCallbacks();
                            window.CloseImmediately();
                            inspect?.Invoke("Closed", window);
                            window.Content = null;
                            window = null;
                        }
                    }).Task.ConfigureAwait(false);
                }
                foreach (string stage in stages) {
                    measured?.Invoke(stage);
                }
            }
        }
    }

    public sealed partial class ViewerWindow {
        internal void PrepareWarmupLayout(BitmapSource source) {
            Dispatcher.VerifyAccess();
            SetImage(source);
            var content = (FrameworkElement)Content;
            content.Measure(new Size(960, 640));
            content.Arrange(new Rect(0, 0, 960, 640));
            content.UpdateLayout();
            picture.LayoutUpdated -= PictureLayoutReady;
            picture.Opacity = 1;
        }

        internal void RenderWarmupContent() {
            Dispatcher.VerifyAccess();
            var target = new RenderTargetBitmap(960, 640, 96, 96, PixelFormats.Pbgra32);
            target.Render((Visual)Content);
        }
    }
}