using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Media.Imaging;
using WordLens.Core;
using WordLens.Viewer;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static int passed;
        [STAThread]
        private static int Main(string[] args) {
            string recoveryDirectory = Path.Combine(Path.GetTempPath(), "WordLensTestRecovery-" + Guid.NewGuid().ToString("N"));
            ExportRecovery.RecoveryDirectory = recoveryDirectory;
            try {
                if (args.Any(arg => arg.StartsWith("--word", StringComparison.Ordinal) || arg == "--index-startup")) {
                    Console.WriteLine("Do not interact with the computer during Word desktop tests. Switching windows, clicking, scrolling, or typing can interrupt Locate.");
                }
                if (args.Length == 3 && args[0] == "--preview-cold-sample") {
                    ColdStartupSample(args[1], args[2]);
                }
                else if (args.Contains("--viewer-warmup")) {
                    ViewerWarmupTests();
                }
                else if (args.Contains("--viewer-runtime")) {
                    ViewerRuntimeTests();
                }
                else if (args.Contains("--preview-startup-performance")) {
                    int scenarioArgument = Array.IndexOf(args, "--scenario");
                    if (scenarioArgument >= 0 && scenarioArgument + 1 >= args.Length) {
                        throw new ArgumentException("--scenario requires a value");
                    }
                    StartupPerformanceProbe(!args.Contains("--no-warmup"), scenarioArgument < 0 ? null : args[scenarioArgument + 1]);
                }
                else if (args.Contains("--preview-startup")) {
                    StartupIndexProbe(openingOnly: true);
                }
                else if (args.Length == 3 && args[0] == "--export-recovery-orphan") {
                    var orphan = ExportRecovery.Register(args[2], args[1]);
                    File.WriteAllText(orphan.TemporaryPath, "orphan");
                    Environment.Exit(0);
                }
                else if (args.Contains("--index-cache")) {
                    DocumentIndexCacheProbe();
                    DocumentIndexResumeProbe();
                }
                else if (args.Contains("--word")) {
                    WordProbe();
                }
                else if (args.Contains("--indexing")) {
                    WordIndexProbe();
                }
                else if (args.Contains("--index-startup")) {
                    StartupIndexProbe();
                }
                else if (args.Contains("--indexing-background")) {
                    WordIndexProbe(false);
                }
                else if (args.Contains("--debug-vsto")) {
                    DebugVstoFixture(args[Array.IndexOf(args, "--debug-vsto") + 1]);
                }
                else if (args.Contains("--debug-indexing")) {
                    DebugIndexingProbe(args[Array.IndexOf(args, "--debug-indexing") + 1]);
                }
                else if (args.Contains("--debug-index-resume")) {
                    DebugIndexingProbe(args[Array.IndexOf(args, "--debug-index-resume") + 1], verifyResume: true);
                }
                else if (args.Contains("--debug-index-crops")) {
                    DebugIndexingProbe(args[Array.IndexOf(args, "--debug-index-crops") + 1], true);
                }
                else if (args.Contains("--acceptance")) {
                    AcceptanceFixture();
                }
                else if (args.Contains("--inspect-addin")) {
                    InspectAddIn();
                }
                else if (args.Contains("--disconnect-addin")) {
                    SetAddIn(false);
                }
                else if (args.Contains("--connect-addin")) {
                    SetAddIn(true);
                }
                else if (args.Contains("--baseline")) {
                    CheckAcceptanceState(false);
                }
                else if (args.Contains("--verify-session")) {
                    CheckAcceptanceState(true);
                }
                else if (args.Contains("--serialization-probe")) {
                    SerializationProbe();
                }
                else if (args.Contains("--debug-document-probe")) {
                    DebugDocumentProbe();
                }
                else if (args.Contains("--debug-document-test")) {
                    DebugDocumentTest();
                }
                else if (args.Contains("--debug-transitions")) {
                    int argument = Array.IndexOf(args, "--debug-transitions") + 1;
                    if (argument >= args.Length) {
                        throw new ArgumentException("--debug-transitions requires a document path.");
                    }
                    DebugTransitionDocument(args[argument]);
                }
                else if (args.Contains("--close-acceptance")) {
                    CloseAcceptance();
                }
                else if (args.Contains("--viewer-icons")) {
                    int preview = Array.IndexOf(args, "--icon-preview");
                    SvgIconTests(preview < 0 ? null : args[preview + 1]);
                    IndexLoaderTests();
                }
                else if (args.Contains("--viewer-controls")) {
                    int preview = Array.IndexOf(args, "--controls-preview");
                    FluentControlsTests(preview < 0 ? null : args[preview + 1]);
                }
                else if (args.Contains("--viewer")) {
                    ViewerProbe();
                }
                else if (args.Contains("--viewer-transitions")) {
                    TransitionViewerTests();
                }
                else if (args.Contains("--viewer-dpi")) {
                    ViewerDpiTests();
                }
                else if (args.Contains("--word-locate-performance-cold")) {
                    LocatePerformanceProbe(true);
                }
                else if (args.Contains("--word-locate-performance")) {
                    LocatePerformanceProbe();
                }
                else if (args.Contains("--word-locate-scroll")) {
                    LocateScrollProbe();
                }
                else if (args.Contains("--word-viewport")) {
                    SourceViewportProbe();
                }
                else if (args.Contains("--word-monitors")) {
                    WordMonitorTests();
                }
                else if (args.Contains("--word-monitors-warm")) {
                    WordMonitorTests(waitForWarmup: true);
                }
                else if (args.Contains("--word-transitions")) {
                    WordTransitionTests();
                }
                else if (args.Contains("--word-close-focus")) {
                    WordTransitionTests(true);
                }
                else if (args.Contains("--viewer-images")) {
                    OversizedImageViewerTests();
                }
                else if (args.Contains("--viewer-zoom")) {
                    WheelZoomTests();
                }
                else if (args.Contains("--pointer-probe")) {
                    PointerProbe();
                }
                else if (args.Contains("--cursor-preview")) {
                    CursorSvgTests(args[Array.IndexOf(args, "--cursor-preview") + 1]);
                }
                else if (args.Contains("--cursor-state")) {
                    CursorState();
                }
                else if (args.Contains("--interactive")) {
                    Interactive();
                }
                else {
                    WindowDpiTests();
                    RepositoryToolTipTests();
                    UnitTests();
                }

                Console.WriteLine("PASS " + passed);
                return 0;
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
            finally {
                if (testRuntime != null) {
                    testRuntime.Dispose();
                    WaitUntil(() => testRuntime.Stopped.IsCompleted);
                }
                if (Directory.Exists(recoveryDirectory)) {
                    Directory.Delete(recoveryDirectory, true);
                }
            }
        }
        private static void Check(bool condition, string name) {
            if (!condition) {
                throw new Exception(name);
            }
            passed++;
            Console.WriteLine("PASS " + name);
        }
        private static void Reject(Action action, string code) {
            try {
                action();
            }
            catch (ImageReadException ex) { Check(ex.Code == code, code); return; }
            throw new Exception("Expected " + code);
        }
        private static ImageSnapshot Read(string xml, string id = null) => FlatOpcReader.Read(xml, Guid.NewGuid(), "test", id, true);
        private static string Package(string drawings, string target = "media/image1.png", string mode = "") =>
            "<pkg:package xmlns:pkg='http://schemas.microsoft.com/office/2006/xmlPackage' xmlns:wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:pic='http://schemas.openxmlformats.org/drawingml/2006/picture' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'>" +
            "<pkg:part pkg:name='/word/document.xml'><pkg:xmlData><root>" + drawings + "</root></pkg:xmlData></pkg:part>" +
            "<pkg:part pkg:name='/word/_rels/document.xml.rels'><pkg:xmlData><Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'><Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/image' Target='" + target + "' " + mode + "/></Relationships></pkg:xmlData></pkg:part>" +
            "<pkg:part pkg:name='/word/media/image1.png' pkg:contentType='image/png'><pkg:binaryData>AQID</pkg:binaryData></pkg:part></pkg:package>";
        private static string Drawing(string id, string crop = "") => "<wp:inline><wp:docPr id='" + id + "'/><a:graphic><pic:pic><pic:blipFill><a:blip r:embed='rId1'/>" + crop + "<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:prstGeom prst='rect'/></pic:spPr></pic:pic></a:graphic></wp:inline>";
        private static void CommandTests() {
            var state = new PreviewState();
            state.Reset(100, 80, 1000, 800);
            Check(state.Scale == 1 && !state.IsFit, "Initial small image capped at 100%");
            state.Fit();
            Check(state.Scale == 9 && state.IsFit, "Active fit may enlarge");
            state.Rotate(1);
            Check(state.Rotation == 90 && Math.Abs(state.Scale - 7.2) < .00001 && state.X == 0, "Fit rotation recalculates and centers");
            state.ActualSize();
            state.Pan(30, -40);
            double imageX = (100 - state.X) / state.Scale, imageY = (50 - state.Y) / state.Scale;
            state.Zoom(1, 100, 50);
            Check(Math.Abs(imageX * state.Scale + state.X - 100) < .00001 && Math.Abs(imageY * state.Scale + state.Y - 50) < .00001, "Rotated zoom preserves screen anchor");
            state.Zoom(100, 0, 0);
            Check(state.Scale == 16 && !state.CanZoomIn, "Maximum manual scale");
            state.Zoom(-100, 0, 0);
            Check(state.Scale == .01 && !state.CanZoomOut, "Minimum manual scale");
            state.Pan(1e9, -1e9);
            Check(Math.Abs(state.X) < 501 && Math.Abs(state.Y) < 401, "Pan retains visible image strip");
            state.Reset(1000000, 1000000, 100, 100);
            Check(state.Scale < .01 && state.IsFit, "Fit below manual minimum");
            state.Zoom(-1, 0, 0);
            Check(state.Scale == .01, "First manual zoom clamps out-of-range fit");
            state.Reset(1, 1, 1000, 1000);
            state.Fit();
            state.Zoom(1, 0, 0);
            Check(state.Scale == 16, "First manual zoom clamps oversized fit");
            state.ActualSize();
            state.Resize(2000, 1000);
            Check(state.Scale == 1, "Fixed scale survives viewport/DPI change");
            state.Fit();
            state.Resize(100, 200);
            Check(state.Scale == 90, "Fit follows viewport resize");
            state.Rotate(1);
            state.Pan(20, 10);
            state.Reset(100, 80, 1000, 800);
            Check(state.Rotation == 0 && state.X == 0 && state.Y == 0, "Switch resets all transforms");
            foreach (string culture in new[] { "zh-CN", "zh-SG", "zh-Hans" }) {
                Check(LanguageSettings.Match(System.Globalization.CultureInfo.GetCultureInfo(culture)).Name == "zh-CN", "Simplified language " + culture);
            }

            foreach (string culture in new[] { "en-GB", "zh-TW", "ja-JP" }) {
                Check(LanguageSettings.Match(System.Globalization.CultureInfo.GetCultureInfo(culture)).Name == "en", "English fallback " + culture);
            }

            Check(ExportService.FileName("测试.docx", false, 12, true) == "测试_图片_12.png", "Unicode default filename");
            Check(ExportService.FileName("", true, 2, false) == "Untitled_Image_2.png", "Untitled default filename");
            Check(ExportService.FileName("bad:name.docx", false, 2, false) == "bad_name_Image_2.png", "Invalid filename characters cleaned");
            var resources = new System.Resources.ResourceManager("WordLens.Viewer.Strings", typeof(ViewerWindow).Assembly);
            var english = resources.GetResourceSet(System.Globalization.CultureInfo.GetCultureInfo("en"), true, true);
            var chinese = resources.GetResourceSet(System.Globalization.CultureInfo.GetCultureInfo("zh-CN"), true, false);
            Check(english.Cast<System.Collections.DictionaryEntry>().All(p => !string.IsNullOrWhiteSpace(chinese.GetString((string)p.Key))), "Complete Chinese resource keys");
            string folder = Path.Combine(Path.GetTempPath(), "WordLensExport-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            try {
                var bitmap = BitmapSource.Create(20, 10, 96, 96, System.Windows.Media.PixelFormats.Bgra32, null, new byte[800], 80);
                bitmap.Freeze();
                string png = Path.Combine(folder, "透明.png"), jpeg = Path.Combine(folder, "white.jpg");
                ExportService.SaveBitmap(bitmap, png, false, CancellationToken.None);
                ExportService.SaveBitmap(bitmap, jpeg, true, CancellationToken.None);
                var result = new BitmapImage();
                result.BeginInit();
                result.CacheOption = BitmapCacheOption.OnLoad;
                result.UriSource = new Uri(png);
                result.EndInit();
                var pixels = new byte[800];
                result.CopyPixels(pixels, 80, 0);
                Check(result.PixelWidth == 20 && result.PixelHeight == 10 && pixels[3] == 0, "PNG export retains dimensions and transparency");
                using (var jpg = new Bitmap(jpeg)) {
                    Check(jpg.Width == 20 && jpg.GetPixel(0, 0).R > 250 && jpg.GetPixel(0, 0).G > 250 && jpg.GetPixel(0, 0).B > 250, "JPEG transparency fills white");
                }

                byte[] original = File.ReadAllBytes(png);
                var cancelled = new CancellationToken(true);
                try {
                    ExportService.SaveBitmap(bitmap, png, false, cancelled);
                }
                catch (OperationCanceledException) { }
                Check(File.ReadAllBytes(png).SequenceEqual(original), "Cancelled export preserves existing destination");
                using (var locked = new FileStream(png, FileMode.Open, FileAccess.Read, FileShare.None)) {
                    bool failed = false;
                    try {
                        ExportService.SaveBitmap(bitmap, png, false, CancellationToken.None);
                    }
                    catch (IOException) { failed = true; }
                    Check(failed, "Locked destination reports failure");
                }
                Check(File.ReadAllBytes(png).SequenceEqual(original) && Directory.GetFiles(folder).Length == 2, "Failed replacement preserves destination and removes temporary output");
                ExportService.SaveBitmap(bitmap, png, false, CancellationToken.None);
                Check(Directory.GetFiles(folder).Length == 2, "Successful overwrite cleans temporary output");
                Check(Directory.GetFiles(ExportRecovery.RecoveryDirectory).Length == 0,
                    "PNG/JPEG, cancellation, overwrite and write failure leave no recovery records");
            }
            finally { Directory.Delete(folder, true); }
        }
        private static void UnitTests() {
            Check(!typeof(WordController).Assembly.GetReferencedAssemblies().Any(name => name.Name.StartsWith("UIAutomation", StringComparison.Ordinal)),
                "Word layer has no UI Automation assembly dependency");
            using (var exportCancellation = new CancellationTokenSource()) {
                int reads = 0;
                try {
                    PictureSource.CaptureWithReader(null, true, null, range => {
                        reads++;
                        exportCancellation.Cancel();
                        return Package(Drawing("1"));
                    }, exportCancellation.Token);
                    throw new Exception("Canceled extraction must not continue parsing or fallback");
                }
                catch (OperationCanceledException) { Check(reads == 1, "Cancellation after XML extraction stops parsing and fallback exports"); }
            }
            ExportRecoveryTests();
            TransitionGeometryTests();
            SvgIconTests();
            CommandTests();
            ClipboardReadRetryTests();
            DocumentIndexFingerprintTests();
            IndexMetadataTests();
            CropRegressionTests();
            ImageLoadingRegressionTests();
            var bounds = new Crop(10000, 20000, 30000, 10000).ToPixels(101, 79);
            Check(bounds.X == 11 && bounds.Y == 16 && bounds.Width == 59 && bounds.Height == 55, "Crop rounds all four edges inward");
            Check(new Crop(0, 0, 70000, 0).ToPixels(100, 80).Width == 30, "Exact rational crop boundary");
            Reject(() => new Crop(-1, 0, 0, 0), "UnsupportedCrop");
            Reject(() => new Crop(50000, 0, 50000, 0), "UnsupportedCrop");
            Check(Read(Package(Drawing("1"))).GetBytes().SequenceEqual(new byte[] { 1, 2, 3 }), "Embedded resource");
            var two = Package(Drawing("1") + Drawing("2", "<a:srcRect l='25000'/>"));
            Reject(() => Read(two), "AmbiguousInstance");
            Check(Read(two, "2").Crop.Left == 25000, "Instance crop isolation");
            Reject(() => Read(two, "3"), "AmbiguousInstance");
            Reject(() => Read(Package(Drawing("1"), "https://example.com/image.png", "TargetMode='External'")), "MissingCachedImage");
            Reject(() => Read(Package(Drawing("1"), "https://example.com/image.png")), "InvalidPackage");
            Reject(() => Read(Package(Drawing("1")).Replace("prst='rect'", "prst='ellipse'")), "UnsupportedCrop");
            Reject(() => Read(Package(Drawing("1")).Replace("<a:fillRect/>", "<a:fillRect l='1'/>")), "UnsupportedCrop");
            var snapshot = Read(Package(Drawing("1")));
            var bytes = snapshot.GetBytes();
            bytes[0] = 9;
            Check(snapshot.GetBytes()[0] == 1, "Immutable snapshot");
            using (var bitmap = new Bitmap(100, 80))
            using (var graphics = Graphics.FromImage(bitmap))
            using (var stream = new MemoryStream()) {
                graphics.Clear(Color.FromArgb(128, 10, 20, 30));
                bitmap.Save(stream, ImageFormat.Png);
                var decoded = ImagePipeline.Decode(new ImageSnapshot(Guid.NewGuid(), "test", stream.ToArray(), "image/png", new Crop(10000, 25000, 20000, 25000)), CancellationToken.None);
                Check(decoded.PixelWidth == 70 && decoded.PixelHeight == 40, "Decoded crop dimensions");
                byte[] pixel = new byte[4];
                decoded.CopyPixels(new System.Windows.Int32Rect(0, 0, 1, 1), pixel, 4, 0);
                Check(pixel[3] == 128, "PNG alpha retained");
            }
        }
        private static void WordProbe() {
            string directory = Path.Combine(Path.GetTempPath(), "WordLensProbe-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            WordInterop.Application app = null;
            WordInterop.Document document = null;
            try {
                app = new WordInterop.Application { Visible = false };
                document = app.Documents.Add();
                foreach (var format in new[] { ImageFormat.Png, ImageFormat.Jpeg, ImageFormat.Bmp }) {
                    string path = Path.Combine(directory, "fixture." + format.ToString().ToLowerInvariant());
                    using (var bitmap = new Bitmap(100, 80))
                    using (var graphics = Graphics.FromImage(bitmap)) {
                        graphics.Clear(Color.CornflowerBlue);
                        bitmap.Save(path, format);
                    }
                    var range = document.Range(document.Content.End - 1, document.Content.End - 1);
                    var shape = document.InlineShapes.AddPicture(path, false, true, range);
                    bool saved = document.Saved;
                    var snapshot = Read(shape.Range.WordOpenXML);
                    var result = ImagePipeline.Decode(snapshot, CancellationToken.None);
                    Check(result.PixelWidth == 100 && result.PixelHeight == 80, "Unsaved " + format);
                    var expected = ImagePipeline.Decode(new ImageSnapshot(Guid.NewGuid(), "source", File.ReadAllBytes(path), snapshot.ContentType, Crop.None), CancellationToken.None);
                    var actualPixels = new byte[100 * 80 * 4];
                    var expectedPixels = new byte[actualPixels.Length];
                    result.CopyPixels(actualPixels, 400, 0);
                    expected.CopyPixels(expectedPixels, 400, 0);
                    Check(actualPixels.SequenceEqual(expectedPixels), "Source pixels " + format);
                    shape.PictureFormat.CropLeft = shape.Width / 4;
                    var cropped = Read(shape.Range.WordOpenXML);
                    Console.WriteLine("Crop=" + cropped.Crop.Left + " Word width=" + shape.Width + " CropLeft=" + shape.PictureFormat.CropLeft);
                    Check(Math.Abs(cropped.Crop.Left - 25000) <= 100, "Unsaved crop " + format);
                    int cropWidth = ImagePipeline.Decode(cropped, CancellationToken.None).PixelWidth;
                    Check(cropWidth == 100 - (int)Math.Ceiling(cropped.Crop.Left / 1000.0), "Crop width excludes partial pixels " + format);
                    Check(document.Saved == saved && document.Path == "", "No document save " + format);
                    var floating = shape.ConvertToShape();
                    var anchor = floating.Anchor.Duplicate;
                    anchor.Expand(WordInterop.WdUnits.wdParagraph);
                    var floatingSnapshot = FlatOpcReader.Read(anchor.WordOpenXML, Guid.NewGuid(), "floating", floating.ID.ToString(), false);
                    Check(floatingSnapshot.Crop.Left == cropped.Crop.Left, "Floating identity " + format);
                    var second = document.Shapes.AddPicture(path, false, true, Anchor: floating.Anchor);
                    second.PictureFormat.CropRight = second.Width / 2;
                    anchor = floating.Anchor.Duplicate;
                    anchor.Expand(WordInterop.WdUnits.wdParagraph);
                    var firstOfTwo = FlatOpcReader.Read(anchor.WordOpenXML, Guid.NewGuid(), "first", floating.ID.ToString(), false);
                    var secondOfTwo = FlatOpcReader.Read(anchor.WordOpenXML, Guid.NewGuid(), "second", second.ID.ToString(), false);
                    Check(firstOfTwo.Crop.Left > 24000 && firstOfTwo.Crop.Right == 0 && secondOfTwo.Crop.Left == 0 && secondOfTwo.Crop.Right > 49000, "Shared anchor instance isolation " + format);
                    second.Delete();
                    floating.Delete();
                    var table = document.Tables.Add(document.Range(0, 0), 1, 1);
                    var cell = table.Cell(1, 1).Range;
                    cell.End -= 1;
                    var inTable = document.InlineShapes.AddPicture(path, false, true, cell);
                    Check(Read(inTable.Range.WordOpenXML).GetBytes().Length > 0, "Table source " + format);
                    table.Delete();
                    var control = document.ContentControls.Add(WordInterop.WdContentControlType.wdContentControlPicture, document.Range(0, 0));
                    var inControl = document.InlineShapes.AddPicture(path, false, true, control.Range);
                    Check(Read(inControl.Range.WordOpenXML).GetBytes().Length > 0, "Picture content control source " + format);
                    control.Delete(true);
                }
                Directory.CreateDirectory(ExportRecovery.RecoveryDirectory);
                string recoveryRecord = RecoveryFixture(ExportRecovery.RecoveryDirectory, directory, out string orphanTemporary);
                File.WriteAllText(orphanTemporary, "startup orphan");
                NavigationProbe(app, document, Path.Combine(directory, "fixture.png"));
                Check(SpinWait.SpinUntil(() => !File.Exists(recoveryRecord) && !File.Exists(orphanTemporary), 5000),
                    "Word controller startup recovers registered orphan in background");
                IndexingProbe(app, Path.Combine(directory, "fixture.png"));
            }
            finally {
                if (document != null) {
                    document.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }

                if (app != null) {
                    app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }
                // Only the unique directory created by this test is removed.
                Directory.Delete(directory, true);
            }
        }
        private static void ViewerProbe() {
            WheelZoomTests();
            PointerInteractionTests();
            OversizedImageViewerTests();
            var window = new ViewerWindow(IntPtr.Zero, System.Globalization.CultureInfo.GetCultureInfo("zh-CN"));
            window.Show();
            window.UpdateLayout();
            Check(window.IsVisible && !window.Topmost && window.WindowStyle == System.Windows.WindowStyle.None, "Borderless non-topmost window");
            PumpViewer(500);
            var layers = (System.Windows.Controls.Grid)window.Content;
            var mask = (System.Windows.Controls.Border)layers.Children[0];
            var root = layers;
            var canvas = (System.Windows.Controls.Grid)layers.Children[1];
            var picture = FindVisual<System.Windows.Controls.Border>(canvas, "Picture");
            Check(window.Cursor == System.Windows.Input.Cursors.Arrow && !window.ForceCursor && picture.Cursor == GrabCursors.Grab && GrabCursors.Grab != GrabCursors.Grabbing,
                "Default arrow preserves distinct grab and grabbing cursors");
            Check(window.AllowsTransparency && Math.Abs(mask.Opacity - 0.5) < 0.001 && root.Opacity == 1,
                "Settled mask is half opaque, content stays opaque");
            var bitmap = BitmapSource.Create(100, 80, 96, 96, System.Windows.Media.PixelFormats.Bgra32, null, new byte[32000], 400);
            bitmap.Freeze();
            window.SetImage(bitmap);
            window.UpdateLayout();
            Check(window.ActualWidth > 0 && window.ActualHeight > 0, "Fullscreen layout available");
            CheckViewerSvgButtons(window);
            var transitions = FindVisual<System.Windows.Controls.Canvas>(canvas, "TransitionCanvas");
            if (System.Windows.SystemParameters.ClientAreaAnimation) {
                Check(transitions.Children.Count == 1 && picture.Visibility == System.Windows.Visibility.Hidden, "Late image starts independent entrance");
            }

            PumpViewer(500);
            Check(picture.Opacity == 1 && transitions.Children.Count == 0 && picture.Background != null, "Image settles opaque with checkerboard and zero offset");
            double width = picture.ActualWidth;
            window.UpdateLayout();
            PumpViewer(30);
            Check(picture.Opacity == 1 && transitions.Children.Count == 0 && picture.ActualWidth == width, "Layout does not replay entrance or change image size");
            var previous = FindVisual<System.Windows.Controls.Button>(window, "PreviousButton");
            var next = FindVisual<System.Windows.Controls.Button>(window, "NextButton");
            var toolbarPrevious = FindVisual<System.Windows.Controls.Button>(window, "ToolbarPreviousButton");
            var toolbarNext = FindVisual<System.Windows.Controls.Button>(window, "ToolbarNextButton");
            Action checkNavigationState = () => Check(toolbarPrevious.IsEnabled == previous.IsEnabled && toolbarNext.IsEnabled == next.IsEnabled,
                "Toolbar navigation matches side navigation boundaries");
            var toolbar = layers.Children[layers.Children.Count - 1];
            Check(FindVisual<System.Windows.Controls.Button>(toolbar, "ToolbarPreviousButton") == toolbarPrevious &&
                FindVisual<System.Windows.Controls.Button>(toolbar, "ToolbarNextButton") == toolbarNext &&
                toolbarPrevious.ActualWidth == 36 && toolbarNext.ActualWidth == 36 &&
                toolbarPrevious.TranslatePoint(new System.Windows.Point(), window).X < toolbarNext.TranslatePoint(new System.Windows.Point(), window).X &&
                toolbarNext.TranslatePoint(new System.Windows.Point(), window).X < FindVisual<System.Windows.Controls.Button>(window, "ZoomOutButton").TranslatePoint(new System.Windows.Point(), window).X,
                "Toolbar starts with previous and next using standard button size");
            var languageField = typeof(ViewerWindow).GetField("language", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
            var refreshText = typeof(ViewerWindow).GetMethod("RefreshText", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
            var originalLanguage = window.InterfaceLanguage;
            var repositoryButton = FindVisual<System.Windows.Controls.Button>(window, "RepositoryButton");
            foreach (string culture in new[] { "zh-CN", "en" }) {
                languageField.SetValue(window, System.Globalization.CultureInfo.GetCultureInfo(culture));
                refreshText.Invoke(window, null);
                Check(Equals(toolbarPrevious.ToolTip, previous.ToolTip) && Equals(toolbarNext.ToolTip, next.ToolTip) &&
                    !string.IsNullOrEmpty(toolbarPrevious.ToolTip as string) &&
                    System.Windows.Automation.AutomationProperties.GetName(toolbarPrevious) == (string)previous.ToolTip &&
                    System.Windows.Automation.AutomationProperties.GetName(toolbarNext) == (string)next.ToolTip,
                    "Toolbar navigation shares translated tooltips and accessible names: " + culture);
                Check(Equals(repositoryButton.ToolTip, RepositoryInfo.ToolTip) &&
                    System.Windows.Automation.AutomationProperties.GetName(repositoryButton) == (culture == "zh-CN" ? "GitHub 仓库" : "GitHub repository"),
                    "Repository retains version tooltip and translated accessible name: " + culture);
            }
            languageField.SetValue(window, originalLanguage);
            refreshText.Invoke(window, null);
            checkNavigationState();
            var save = FindVisual<System.Windows.Controls.Button>(window, "SaveButton");
            var copy = FindVisual<System.Windows.Controls.Button>(window, "CopyButton");
            Check(copy.IsEnabled && save.IsEnabled, "Index pending permits copy and save of loaded image");
            Check(!previous.IsEnabled && !next.IsEnabled, "Initial single entry disables arrows");
            var number = (System.Windows.Controls.TextBlock)typeof(ViewerWindow).GetField("number", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance).GetValue(window);
            Check(number.Text == "1 / 1", "Pending index displays actual initial count");
            window.SetIndex(1, 3, false);
            checkNavigationState();
            Check(previous.IsEnabled && next.IsEnabled && save.IsEnabled && copy.IsEnabled && number.Text == "2 / 3",
                "Pending index permits navigation within known entries and displays actual position");
            window.SetIndex(2, 3, false);
            checkNavigationState();
            Check(previous.IsEnabled && !next.IsEnabled && save.IsEnabled && copy.IsEnabled, "Pending index respects known final boundary and permits image export");
            window.SetIndex(0, 1);
            checkNavigationState();
            Check(copy.IsEnabled && System.Windows.Input.KeyboardNavigation.GetTabIndex(copy) == System.Windows.Input.KeyboardNavigation.GetTabIndex(save) + 1,
                "Copy follows save in tab order and enables with image");
            var languageButton = FindVisual<System.Windows.Controls.Button>(window, "LanguageButton");
            var close = FindVisual<System.Windows.Controls.Button>(window, "CloseButton");
            Check(copy.TranslatePoint(new System.Windows.Point(), window).X > save.TranslatePoint(new System.Windows.Point(), window).X,
                "Copy appears after save");
            CheckTopRightControls(window, languageButton, close, window.ActualWidth < 700 ? 16 : 40);
            Check(FindVisual<System.Windows.Controls.Button>(layers.Children[layers.Children.Count - 1], "LanguageButton") == null,
                "Language is absent from bottom toolbar");
            Check(System.Windows.Input.KeyboardNavigation.GetTabIndex(close) == 0 &&
                System.Windows.Input.KeyboardNavigation.GetTabIndex(languageButton) == 1 &&
                System.Windows.Input.KeyboardNavigation.GetTabIndex(repositoryButton) == 2 &&
                System.Windows.Input.KeyboardNavigation.GetTabIndex(previous) == 3 &&
                System.Windows.Input.KeyboardNavigation.GetTabIndex(next) == 4 &&
                System.Windows.Input.KeyboardNavigation.GetTabIndex(toolbarPrevious) == 5 &&
                System.Windows.Input.KeyboardNavigation.GetTabIndex(toolbarNext) == 6 &&
                System.Windows.Input.KeyboardNavigation.GetTabIndex(FindVisual<System.Windows.Controls.Button>(window, "LocateButton")) == 7 &&
                System.Windows.Input.KeyboardNavigation.GetTabIndex(FindVisual<System.Windows.Controls.Button>(window, "ZoomOutButton")) == 8,
                "Tab order starts with close, language, repository, navigation and toolbar");
            languageButton.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(languageButton.ContextMenu.IsOpen && ReferenceEquals(languageButton.ContextMenu.PlacementTarget, languageButton) &&
                languageButton.ContextMenu.Items.Count == 3, "Relocated language button opens its language menu");
            languageButton.ContextMenu.IsOpen = false;
            int copies = 0;
            int saves = 0;
            window.CopyRequested += () => copies++;
            window.SaveRequested += () => saves++;
            window.SetIndex(0, 1, false);
            save.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            copy.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            var copyKey = new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, System.Windows.PresentationSource.FromVisual(window), 0, System.Windows.Input.Key.C) {
                RoutedEvent = System.Windows.Input.Keyboard.PreviewKeyDownEvent
            };
            var handleKey = typeof(ViewerWindow).GetMethod("HandleKey", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
            var saveKey = new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, System.Windows.PresentationSource.FromVisual(window), 0, System.Windows.Input.Key.S) {
                RoutedEvent = System.Windows.Input.Keyboard.PreviewKeyDownEvent
            };
            handleKey.Invoke(window, new object[] { saveKey, System.Windows.Input.ModifierKeys.Control });
            Check(saves == 2 && saveKey.Handled, "Button and Ctrl+S dispatch save while index is pending");
            handleKey.Invoke(window, new object[] { copyKey, System.Windows.Input.ModifierKeys.Control });
            Check(copies == 2 && copyKey.Handled, "Button and Ctrl+C dispatch copy while index is pending");
            typeof(ViewerWindow).GetField("composing", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance).SetValue(window, true);
            handleKey.Invoke(window, new object[] { copyKey, System.Windows.Input.ModifierKeys.Control });
            typeof(ViewerWindow).GetField("composing", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance).SetValue(window, false);
            Check(copies == 2, "IME composition suppresses Ctrl+C");
            var savingField = typeof(ViewerWindow).GetField("saving", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
            savingField.SetValue(window, true);
            window.SetIndex(0, 2, false);
            handleKey.Invoke(window, new object[] { saveKey, System.Windows.Input.ModifierKeys.Control });
            Check(!save.IsEnabled && copy.IsEnabled && saves == 2, "Index publication keeps active save disabled including shortcut");
            savingField.SetValue(window, false);
            window.SetIndex(0, 1, false);
            Check(!previous.IsEnabled && !next.IsEnabled && save.IsEnabled, "Single image keeps both arrows disabled");
            window.SetIndex(0, 3);
            checkNavigationState();
            Check(!previous.IsEnabled && next.IsEnabled, "First image boundary");
            int navigation = 0;
            window.NavigateRequested += direction => navigation += direction;
            next.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(navigation == 1, "Navigation command reaches controller");
            toolbarNext.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(navigation == 2, "Toolbar next dispatches the same navigation command");
            window.SetIndex(1, 3);
            toolbarPrevious.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(navigation == 1, "Toolbar previous dispatches the same navigation command");
            foreach (var key in new[] { System.Windows.Input.Key.Left, System.Windows.Input.Key.Right }) {
                var keyEvent = new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, System.Windows.PresentationSource.FromVisual(window), 0, key) {
                    RoutedEvent = System.Windows.Input.Keyboard.PreviewKeyDownEvent
                };
                handleKey.Invoke(window, new object[] { keyEvent, System.Windows.Input.ModifierKeys.None });
                Check(keyEvent.Handled && navigation == (key == System.Windows.Input.Key.Left ? 0 : 1), "Arrow key navigation remains available: " + key);
            }
            window.SetIndex(2, 3);
            checkNavigationState();
            Check(previous.IsEnabled && !next.IsEnabled, "Last image boundary");
            var clockwise = FindVisual<System.Windows.Controls.Button>(window, "ClockwiseButton");
            for (int n = 0; n < 4; n++) {
                clockwise.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            }

            Check(window.State.Rotation == 0, "Toolbar rotation completes full turn");
            var fit = FindVisual<System.Windows.Controls.Button>(window, "FitButton");
            fit.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(window.State.IsFit && window.State.Scale > 1, "Explicit fit enlarges small image");
            var zoom = FindVisual<System.Windows.Controls.Button>(window, "ZoomInButton");
            zoom.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(!window.State.IsFit, "Manual toolbar zoom exits fit");
            window.State.ActualSize();
            window.State.Pan(100, -70);
            double centerX = window.State.X, centerY = window.State.Y;
            zoom.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(Math.Abs(window.State.Scale - 1.2) < .00001 && window.State.X == centerX && window.State.Y == centerY,
                "Toolbar zoom in preserves displaced image center");
            var zoomOut = FindVisual<System.Windows.Controls.Button>(window, "ZoomOutButton");
            clockwise.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            zoomOut.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(Math.Abs(window.State.Scale - 1) < .00001 && window.State.X == centerX && window.State.Y == centerY,
                "Rotated toolbar zoom out preserves displaced image center");
            var keyboardSource = System.Windows.PresentationSource.FromVisual(window);
            foreach (var key in new[] { System.Windows.Input.Key.Add, System.Windows.Input.Key.OemPlus, System.Windows.Input.Key.Subtract, System.Windows.Input.Key.OemMinus }) {
                double beforeScale = window.State.Scale;
                var keyEvent = new System.Windows.Input.KeyEventArgs(System.Windows.Input.Keyboard.PrimaryDevice, keyboardSource, 0, key) {
                    RoutedEvent = System.Windows.Input.Keyboard.PreviewKeyDownEvent
                };
                window.RaiseEvent(keyEvent);
                double expectedScale = beforeScale * (key == System.Windows.Input.Key.Add || key == System.Windows.Input.Key.OemPlus ? 1.2 : 1 / 1.2);
                Check(keyEvent.Handled && Math.Abs(window.State.Scale - expectedScale) < .00001 && window.State.X == centerX && window.State.Y == centerY,
                    "Rotated keyboard zoom preserves displaced image center: " + key);
            }
            window.State.Zoom(1, 20, 30);
            centerX = window.State.X;
            centerY = window.State.Y;
            zoom.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(window.State.X == centerX && window.State.Y == centerY, "Toolbar zoom preserves center displaced by pointer zoom");
            window.State.Pan(1e9, -1e9);
            zoomOut.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            double visibleWidth = window.State.Height * window.State.Scale, visibleHeight = window.State.Width * window.State.Scale;
            Check(Math.Abs(window.State.X) < (window.State.ViewWidth + visibleWidth) / 2 &&
                Math.Abs(window.State.Y) < (window.State.ViewHeight + visibleHeight) / 2,
                "Center zoom out still constrains image to remain visible");
            var closePosition = close.TranslatePoint(new System.Windows.Point(), window);
            window.State.Pan(100, 100);
            clockwise.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(close.TranslatePoint(new System.Windows.Point(), window) == closePosition, "Image transforms leave close control fixed");
            window.SetLoading();
            window.SetIndex(1, 3, false);
            checkNavigationState();
            handleKey.Invoke(window, new object[] { copyKey, System.Windows.Input.ModifierKeys.Control });
            handleKey.Invoke(window, new object[] { saveKey, System.Windows.Input.ModifierKeys.Control });
            Check(saves == 2, "Loading disables save shortcut while index is pending");
            Check(!copy.IsEnabled && copies == 2, "Loading disables copy including shortcut");
            Check(!save.IsEnabled && !zoom.IsEnabled && previous.IsEnabled && close.IsEnabled, "Loading keeps navigation and close, disables image commands");
            window.SetError("LoadFailed");
            checkNavigationState();
            handleKey.Invoke(window, new object[] { copyKey, System.Windows.Input.ModifierKeys.Control });
            handleKey.Invoke(window, new object[] { saveKey, System.Windows.Input.ModifierKeys.Control });
            Check(!copy.IsEnabled && !save.IsEnabled && copies == 2 && saves == 2, "Error disables copy and save including shortcuts while index is pending");
            int retries = 0;
            window.RetryRequested += () => retries++;
            FindVisual<System.Windows.Controls.Button>(window, "RetryButton").RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            Check(retries == 1 && previous.IsEnabled, "Error exposes retry and navigation");
            window.Width = 420;
            window.Height = 640;
            window.UpdateLayout();
            PumpViewer(30);
            CheckTopRightControls(window, languageButton, close, 16);
            var toolbarPosition = toolbarPrevious.TranslatePoint(new System.Windows.Point(), window);
            Check(toolbarPrevious.IsVisible && toolbarNext.IsVisible && toolbarPosition.X >= 0 && toolbarPosition.Y >= 0 &&
                toolbarNext.TranslatePoint(new System.Windows.Point(toolbarNext.ActualWidth, toolbarNext.ActualHeight), window).X <= window.ActualWidth &&
                copy.TranslatePoint(new System.Windows.Point(), window).Y > toolbarPosition.Y,
                "Narrow toolbar keeps navigation visible and wraps later groups");
            Check(Math.Abs(canvas.ActualHeight - layers.ActualHeight) < .001 && Math.Abs(canvas.ActualWidth - layers.ActualWidth) < .001,
                "Wrapped toolbar overlays the full-window image canvas");
            window.SetImage(bitmap);
            window.UpdateLayout();
            PumpViewer(500);
            window.State.Pan(0, window.State.ViewHeight / 2 - 10 * window.State.ViewHeight / canvas.ActualHeight);
            zoom.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            window.UpdateLayout();
            var bottomHit = layers.InputHitTest(new System.Windows.Point(canvas.ActualWidth / 2, canvas.ActualHeight - 10));
            Check(bottomHit is System.Windows.Controls.Image || ReferenceEquals(bottomHit, picture),
                "Panned image remains visible and interactive below the floating toolbar");
            window.SetImage(bitmap);
            window.SetError("LoadFailed");
            window.UpdateLayout();
            PumpViewer(30);
            Check(picture.Visibility == System.Windows.Visibility.Collapsed && transitions.Children.Count == 0,
                "Error cancels pending entrance");
            window.SetError("LoadFailed");
            close.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
            PumpViewer(500);
            Check(!window.IsVisible, "Error window closes after fade");
            var loading = new ViewerWindow(IntPtr.Zero, System.Globalization.CultureInfo.GetCultureInfo("en"));
            loading.Show();
            loading.Close();
            loading.SetImage(bitmap);
            PumpViewer(500);
            Check(!loading.IsVisible, "Close during loading ignores late image");
            var animating = new ViewerWindow(IntPtr.Zero, System.Globalization.CultureInfo.GetCultureInfo("en"));
            animating.Show();
            animating.SetImage(bitmap);
            animating.UpdateLayout();
            animating.Close();
            PumpViewer(500);
            Check(!animating.IsVisible, "Close during entrance completes");
            ClipboardProbe();
        }
        private static void CheckTopRightControls(ViewerWindow window, System.Windows.Controls.Button language, System.Windows.Controls.Button close, double edge) {
            var repository = FindVisual<System.Windows.Controls.Button>(window, "RepositoryButton");
            Check(FindVisual<System.Windows.Controls.Button>(window, "ApplicationInfoButton") == null, "Separate information button is removed");
            var repositoryPosition = repository.TranslatePoint(new System.Windows.Point(), window);
            var languagePosition = language.TranslatePoint(new System.Windows.Point(), window);
            var closePosition = close.TranslatePoint(new System.Windows.Point(), window);
            Check(language.ActualWidth == 44 && language.ActualHeight == 44 && close.ActualWidth == 44 && close.ActualHeight == 44 &&
                Math.Abs(closePosition.X - languagePosition.X - 52) < .001 && Math.Abs(closePosition.Y - languagePosition.Y) < .001 &&
                Math.Abs(closePosition.Y - edge) < .001 && Math.Abs(window.ActualWidth - closePosition.X - close.ActualWidth - edge) < .001,
                "Language sits left of close with matching size, eight-pixel gap and responsive edge margin" +
                " window=" + window.ActualWidth + "," + window.ActualHeight + " language=" + languagePosition +
                " close=" + closePosition + " size=" + close.ActualWidth + "," + close.ActualHeight + " edge=" + edge);
            Check(repository.ActualWidth == 44 && repository.ActualHeight == 44 &&
                Math.Abs(languagePosition.X - repositoryPosition.X - 52) < .001 && Math.Abs(languagePosition.Y - repositoryPosition.Y) < .001,
                "Repository sits left of language with matching size and eight-pixel gap");
        }
        private static T FindVisual<T>(System.Windows.DependencyObject parent, string name) where T : System.Windows.FrameworkElement {
            if (parent is T element && element.Name == name) {
                return element;
            }

            for (int n = 0; n < System.Windows.Media.VisualTreeHelper.GetChildrenCount(parent); n++) {
                var found = FindVisual<T>(System.Windows.Media.VisualTreeHelper.GetChild(parent, n), name);
                if (found != null) {
                    return found;
                }
            }
            return null;
        }
        private static void PumpViewer(int milliseconds) {
            var frame = new System.Windows.Threading.DispatcherFrame();
            var timer = new System.Windows.Threading.DispatcherTimer { Interval = TimeSpan.FromMilliseconds(milliseconds) };
            timer.Tick += (s, e) => { timer.Stop(); frame.Continue = false; };
            timer.Start();
            System.Windows.Threading.Dispatcher.PushFrame(frame);
        }
        private static void Interactive() {
            // Development harness only: out-of-process event delivery is not VSTO acceptance.
            var app = new WordInterop.Application { Visible = true };
            var document = app.Documents.Add();
            using (var controller = new WordController(app)) {
                Console.WriteLine("Interactive harness: close this test Word instance to exit.");
                ((WordInterop.ApplicationEvents4_Event)app).Quit += () => System.Windows.Forms.Application.ExitThread();
                System.Windows.Forms.Application.Run();
            }
        }
        private static void AcceptanceFixture() {
            string path = Path.Combine(Path.GetTempPath(), "WordLens-acceptance-" + Guid.NewGuid().ToString("N") + ".png");
            using (var bitmap = new Bitmap(400, 240))
            using (var graphics = Graphics.FromImage(bitmap)) {
                graphics.FillRectangle(Brushes.Red, 0, 0, 100, 240);
                graphics.FillRectangle(Brushes.LimeGreen, 100, 0, 100, 240);
                graphics.FillRectangle(Brushes.DodgerBlue, 200, 0, 100, 240);
                graphics.FillRectangle(Brushes.Gold, 300, 0, 100, 240);
                bitmap.Save(path, ImageFormat.Png);
            }
            var app = (WordInterop.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("Word.Application");
            var document = app.Documents.Add();
            document.Content.Text = "WordLens acceptance - UNSAVED\rDouble-click this text: native word selection.\rINLINE: cropped to GREEN + BLUE\r\rFLOATING: full RED GREEN BLUE YELLOW\r\rTABLE\r\rCONTROL\r\r";
            var inline = document.InlineShapes.AddPicture(path, false, true, document.Paragraphs[4].Range);
            inline.Width = 150;
            inline.Height = 90;
            // Crop units refer to the original picture dimensions, independent of layout scaling.
            inline.PictureFormat.CropLeft = 75;
            inline.PictureFormat.CropRight = 75;
            var floating = document.Shapes.AddPicture(path, false, true, Width: 150, Height: 90, Anchor: document.Paragraphs[6].Range);
            floating.WrapFormat.Type = WordInterop.WdWrapType.wdWrapTopBottom;
            var table = document.Tables.Add(document.Paragraphs[8].Range, 1, 1);
            var cell = table.Cell(1, 1).Range;
            cell.End -= 1;
            var tableImage = document.InlineShapes.AddPicture(path, false, true, cell);
            tableImage.Width = 100;
            tableImage.Height = 60;
            var control = document.ContentControls.Add(WordInterop.WdContentControlType.wdContentControlPicture, document.Range(document.Content.End - 1, document.Content.End - 1));
            var controlImage = document.InlineShapes.AddPicture(path, false, true, control.Range);
            controlImage.Width = 100;
            controlImage.Height = 60;
            document.Range(0, 0).Select();
            app.ActiveWindow.View.Zoom.Percentage = 100;
            Console.WriteLine("Fixture ready. Unsaved=" + !document.Saved + "; AddIn connected=" + app.COMAddIns.Item("WordLens.AddIn").Connect);
            File.Delete(path); // Pictures are embedded; the real VSTO host owns the session.
        }
        private static void InspectAddIn() {
            var app = (WordInterop.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("Word.Application");
            app.COMAddIns.Update();
            foreach (Microsoft.Office.Core.COMAddIn addIn in app.COMAddIns) {
                Console.WriteLine(addIn.ProgId + " Connected=" + addIn.Connect);
            }
        }
        private static void SetAddIn(bool connected) {
            var app = (WordInterop.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("Word.Application");
            var addIn = app.COMAddIns.Item("WordLens.AddIn");
            addIn.Connect = connected;
            Console.WriteLine("WordLens connected=" + addIn.Connect);
        }
        private static void CheckAcceptanceState(bool verify) {
            var app = (WordInterop.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("Word.Application");
            var doc = app.ActiveDocument;
            if (!doc.Content.Text.StartsWith("WordLens acceptance - UNSAVED")) {
                throw new Exception("Not the acceptance fixture.");
            }

            string xmlHash;
            using (var hash = System.Security.Cryptography.SHA256.Create()) {
                xmlHash = Convert.ToBase64String(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(doc.WordOpenXML)));
            }

            string shapeId = "none";
            try {
                if (app.Selection.ShapeRange.Count == 1) {
                    shapeId = app.Selection.ShapeRange[1].ID.ToString();
                }
            }
            catch { }
            object selectedObject = shapeId == "none" ? (object)app.Selection.Range : app.Selection.ShapeRange[1];
            app.ActiveWindow.GetPoint(out int left, out int top, out int width, out int height, selectedObject);
            var values = new[] { xmlHash, doc.Saved.ToString(), doc.Path.Length.ToString(), GetClipboardSequenceNumber().ToString(),
                app.Selection.Range.Start.ToString(), app.Selection.Range.End.ToString(), shapeId,
                app.ActiveWindow.VerticalPercentScrolled.ToString(), app.ActiveWindow.HorizontalPercentScrolled.ToString(),
                left.ToString(), top.ToString(), width.ToString(), height.ToString() };
            var path = Path.Combine(Directory.GetCurrentDirectory(), "artifacts", "acceptance-baseline.txt");
            if (!verify) {
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                File.WriteAllLines(path, values);
                Console.WriteLine("Acceptance baseline captured.");
                return;
            }
            var before = File.ReadAllLines(path);
            var labels = new[] { "Document XML unchanged", "Saved state unchanged", "Unsaved document remains unsaved", "Clipboard sequence unchanged", "Selection start restored", "Selection end restored", "Shape selection restored", "Vertical scroll restored", "Horizontal scroll restored", "Picture screen X unchanged", "Picture screen Y unchanged", "Picture screen width unchanged", "Picture screen height unchanged" };
            for (int i = 0; i < values.Length; i++) {
                Check(before[i] == values[i], labels[i]);
            }
        }
        [System.Runtime.InteropServices.DllImport("user32.dll")] private static extern uint GetClipboardSequenceNumber();
        private static void CloseAcceptance() {
            var app = (WordInterop.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("Word.Application");
            var fixtures = app.Documents.Cast<WordInterop.Document>().Where(doc => doc.Path.Length == 0 &&
                doc.Content.Text.StartsWith("WordLens acceptance - UNSAVED")).ToArray();
            if (fixtures.Length != 1) {
                throw new Exception("Expected exactly one unsaved acceptance fixture.");
            }

            fixtures[0].Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
        }
        private static void SerializationProbe() {
            string path = Path.Combine(Path.GetTempPath(), "WordLens-resolution-" + Guid.NewGuid().ToString("N") + ".png");
            WordInterop.Application app = null;
            WordInterop.Document doc = null;
            try {
                using (var bitmap = new Bitmap(400, 240))
                using (var graphics = Graphics.FromImage(bitmap)) {
                    graphics.Clear(Color.LimeGreen);
                    bitmap.Save(path, ImageFormat.Png);
                }
                app = new WordInterop.Application { Visible = false };
                doc = app.Documents.Add();
                var picture = doc.InlineShapes.AddPicture(path, false, true);
                picture.Width = 100;
                picture.Height = 60;
                for (int i = 0; i < 3; i++) {
                    var source = ImagePipeline.Decode(Read(picture.Range.WordOpenXML), CancellationToken.None);
                    Check(source.PixelWidth == 400 && source.PixelHeight == 240, "Source resolution after serialization " + i);
                    string ignored = doc.WordOpenXML;
                }
            }
            finally {
                if (doc != null) {
                    doc.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }

                if (app != null) {
                    app.Quit(WordInterop.WdSaveOptions.wdDoNotSaveChanges);
                }

                File.Delete(path);
            }
        }
    }
}