using System;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Viewer;
using WordLens.Word;
using Office = Microsoft.Office.Core;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void DebugTransitionDocument(string path) {
            path = Path.GetFullPath(path);
            byte[] before = File.ReadAllBytes(path);
            WordInterop.Application app = null;
            WordInterop.Document doc = null;
            try {
                app = new WordInterop.Application { Visible = true };
                doc = app.Documents.Open(path, ReadOnly: true, AddToRecentFiles: false, Visible: true);
                Check(doc.ReadOnly && doc.InlineShapes.Count >= 2, "Read-only transition fixture has two inline pictures");
                CheckZoomTransitions(doc, "Original fixture");
            }
            finally {
                try {
                    if (doc != null) {
                        doc.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                    }
                }
                finally {
                    try {
                        if (app != null) {
                            app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                        }
                    }
                    finally {
                        using (var hash = System.Security.Cryptography.SHA256.Create()) {
                            Check(hash.ComputeHash(before).SequenceEqual(hash.ComputeHash(File.ReadAllBytes(path))),
                                "Transition fixture SHA256 remains unchanged");
                        }
                    }
                }
            }
        }
        private static void WordZoomTransitionTests(WordInterop.Application app, string directory) {
            WordInterop.Document doc = app.Documents.Add();
            try {
                doc.Content.Text = "\r\r";
                for (int i = 0; i < 2; i++) {
                    string path = Path.Combine(directory, "zoom-" + i + ".png");
                    using (var image = new System.Drawing.Bitmap(i == 0 ? 450 : 553, i == 0 ? 140 : 155)) {
                        image.Save(path, System.Drawing.Imaging.ImageFormat.Png);
                    }
                    var picture = doc.InlineShapes.AddPicture(path, false, true,
                        i == 0 ? doc.Range(0, 0) : doc.Range(doc.Content.End - 1, doc.Content.End - 1));
                    picture.LockAspectRatio = Office.MsoTriState.msoFalse;
                    picture.Width = i == 0 ? 260.3f : 414.75f;
                    picture.Height = i == 0 ? 81f : 116.25f;
                    Marshal.ReleaseComObject(picture);
                }
                CheckZoomTransitions(doc, "Synthetic fixture");
            }
            finally { doc.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges); }
        }
        private static void CheckZoomTransitions(WordInterop.Document doc, string label) {
            var window = doc.ActiveWindow;
            window.WindowState = WordInterop.WdWindowState.wdWindowStateMaximize;
            window.View.Type = WordInterop.WdViewType.wdPrintView;
            doc.Repaginate();
            foreach (int zoom in new[] { 100, 110, 125 }) {
                window.View.Zoom.Percentage = zoom;
                for (int i = 1; i <= 2; i++) {
                    var range = doc.InlineShapes[i].Range.Duplicate;
                    try {
                        window.ScrollIntoView(range);
                        PumpViewer(50);
                        int scroll = window.VerticalPercentScrolled;
                        var bounds = PicturePosition.TryGet(window, range, true, null);
                        string name = label + " zoom=" + zoom + " image=" + i;
                        Check(bounds.HasValue, name + " has actual screen bounds");
                        Check(window.VerticalPercentScrolled == scroll, name + " lookup does not scroll");
                        var snapshot = PictureSource.Capture(range, true).Read(Guid.NewGuid(), "transition", true);
                        var bitmap = ImagePipeline.Decode(snapshot, CancellationToken.None);
                        Check(snapshot.CanAnimateFromWord, name + " orientation permits position animation");
                        Console.WriteLine(name + " bounds=" + bounds.Value + " pixels=" + bitmap.PixelWidth + "x" + bitmap.PixelHeight);
                        var nextRange = doc.InlineShapes[i == 1 ? 2 : 1].Range.Duplicate;
                        try {
                            var next = ImagePipeline.Decode(PictureSource.Capture(nextRange, true).Read(Guid.NewGuid(), "next", true), CancellationToken.None);
                            CheckPicturePositionAnimation(window, range, bitmap, next, bounds.Value, name);
                        }
                        finally { Marshal.ReleaseComObject(nextRange); }
                    }
                    finally { Marshal.ReleaseComObject(range); }
                }
            }
        }
        private static void CheckPicturePositionAnimation(WordInterop.Window source, WordInterop.Range range, BitmapSource bitmap, BitmapSource next, Rect bounds, string name) {
            var viewer = new ViewerWindow(new IntPtr(source.Hwnd), CultureInfo.GetCultureInfo("en"), bounds) { AnimationOverride = true };
            try {
                viewer.Show();
                viewer.UpdateLayout();
                viewer.SetLoading();
                viewer.SetImage(bitmap);
                viewer.UpdateLayout();
                viewer.UpdateLayout();
                var canvas = FindVisual<Grid>(viewer, "ImageCanvas");
                var origin = canvas.PointToScreen(new Point());
                double dpiX = TransitionField<double>(viewer, "dpiX"), dpiY = TransitionField<double>(viewer, "dpiY");
                Check(TransitionGeometry.TryMap(bounds, new Rect(origin.X, origin.Y, canvas.ActualWidth * dpiX, canvas.ActualHeight * dpiY),
                    bitmap.PixelWidth, bitmap.PixelHeight, dpiX, dpiY, out Point center, out double scale), name + " passes unchanged aspect-ratio gate");
                var ghost = FindVisual<System.Windows.Controls.Border>(viewer, "TransitionPicture");
                var actualCenter = TransitionField<TranslateTransform>(viewer, "transitionCenter");
                Check(ghost != null && ghost.Opacity == 1 && actualCenter.HasAnimatedProperties &&
                    Math.Abs(actualCenter.X - center.X) * dpiX <= 2 && Math.Abs(actualCenter.Y - center.Y) * dpiY <= 2 &&
                    Math.Abs(TransitionField<ScaleTransform>(viewer, "transitionScale").ScaleX - scale) < .001,
                    name + " opens from Word position instead of fading");
                PumpViewer(450);
                Check(FindVisual<System.Windows.Controls.Border>(viewer, "TransitionPicture") == null, name + " opening completes");

                // Navigation uses the same loader, but must not replay the initial source position.
                viewer.SetLoading();
                viewer.SetImage(next);
                viewer.UpdateLayout();
                viewer.UpdateLayout();
                ghost = FindVisual<System.Windows.Controls.Border>(viewer, "TransitionPicture");
                Check(ghost != null && ghost.Opacity == 0 && viewer.State.Width == next.PixelWidth && viewer.State.Height == next.PixelHeight &&
                    !TransitionField<TranslateTransform>(viewer, "transitionCenter").HasAnimatedProperties,
                    name + " navigation stays an in-place fade");
                PumpViewer(450);
                viewer.SetLoading();
                viewer.SetImage(bitmap);
                viewer.UpdateLayout();
                PumpViewer(450);
                viewer.CloseTargetRequested = () => PicturePosition.TryGet(source, range, true, null);
                viewer.Close();
                ghost = FindVisual<System.Windows.Controls.Border>(viewer, "TransitionPicture");
                Check(ghost != null && ghost.Opacity == 1 && TransitionField<TranslateTransform>(viewer, "transitionCenter").HasAnimatedProperties &&
                    TransitionField<ScaleTransform>(viewer, "transitionScale").HasAnimatedProperties,
                    name + " closes to freshly queried Word position instead of fading");
                PumpViewer(450);
                Check(!viewer.IsVisible, name + " animated close completes");
            }
            finally { viewer.CloseImmediately(); }
        }
    }
}