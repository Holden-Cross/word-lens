using System;
using System.Reflection;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Threading;
using WordLens.Core;
using WordLens.Viewer;
using WordLens.Word;
using WordInterop = Microsoft.Office.Interop.Word;

namespace WordLens.Tests {
    internal static partial class Program {
        private static T ControllerField<T>(WordController controller, string name) => (T)typeof(WordController).GetField(name, BindingFlags.Instance | BindingFlags.NonPublic).GetValue(controller);
        private static void SetControllerField(WordController controller, string name, object value) => typeof(WordController).GetField(name, BindingFlags.Instance | BindingFlags.NonPublic).SetValue(controller, value);
        private static void WaitUntil(Func<bool> condition) {
            var timeout = System.Diagnostics.Stopwatch.StartNew();
            while (!condition() && timeout.ElapsedMilliseconds < 15000) {
                PumpViewer(20);
            }

            Check(condition(), "Async session completes within deadline");
        }
        // Bypass only hit detection. Exercise the real index, extraction, requests, cache and window in a private Word instance.
        private static void NavigationProbe(WordInterop.Application app, WordInterop.Document document, string path) {
            var first = document.InlineShapes.AddPicture(path, false, true, document.Range(0, 0));
            var middle = document.InlineShapes.AddPicture(path, false, true, document.Range(document.Content.End - 1, document.Content.End - 1));
            middle.PictureFormat.CropLeft = middle.Width / 4;
            var last = document.InlineShapes.AddPicture(path, false, true, document.Range(document.Content.End - 1, document.Content.End - 1));
            last.PictureFormat.CropRight = last.Width / 2;
            var floating = document.Shapes.AddPicture(path, false, true, Anchor: first.Range);
            string before = document.WordOpenXML;
            bool saved = document.Saved;
            var previousContext = SynchronizationContext.Current;
            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext());
            using (var controller = new WordController(app)) {
                try {
                    var session = Guid.NewGuid();
                    SetControllerField(controller, "source", document.ActiveWindow);
                    SetControllerField(controller, "document", document);
                    SetControllerField(controller, "hwnd", new IntPtr(document.ActiveWindow.Hwnd));
                    SetControllerField(controller, "session", session);
                    SetControllerField(controller, "pending", true);
                    SetControllerField(controller, "initialRange", middle.Range.Duplicate);
                    SetControllerField(controller, "initialInline", true);
                    var snapshot = FlatOpcReader.Read(middle.Range.WordOpenXML, session, "initial", null, true);
                    typeof(WordController).GetMethod("Open", BindingFlags.NonPublic | BindingFlags.Instance).Invoke(controller, new object[] { session, snapshot, null });
                    WaitUntil(() => ControllerField<bool>(controller, "indexReady") && ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                    var viewer = ControllerField<ViewerSession>(controller, "viewer");
                    var entries = ControllerField<System.Collections.IList>(controller, "pictures");
                    Check(entries.Count == 4 && ControllerField<int>(controller, "currentIndex") == 2, "Mixed index sorts by body/anchor and opens clicked instance");
                    const string next = "NextButton", previous = "PreviousButton";
                    Action<string> click = name => {
                        int version = ControllerField<int>(controller, "requestVersion");
                        SessionDo(viewer, w => FindVisual<Button>(w, name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent)));
                        if (name == next || name == previous) {
                            WaitUntil(() => ControllerField<int>(controller, "requestVersion") != version);
                            // Observe the loading generation before sending the next command.
                            SessionDo(viewer, w => { });
                        }
                    };
                    click(next);
                    click(previous);
                    click(previous);
                    WaitUntil(() => ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                    Check(ControllerField<int>(controller, "currentIndex") == 1 && ControllerField<ImageSnapshot>(controller, "currentSnapshot").Crop.Left == 0, "Rapid navigation accepts last target only");
                    WaitUntil(() => ControllerField<System.Collections.IDictionary>(controller, "cache").Count >= 2);
                    Check(ControllerField<System.Collections.IDictionary>(controller, "cache").Count <= 3, "Neighbor cache bounded to three");
                    var captured = ControllerField<ImageSnapshot>(controller, "currentSnapshot");
                    click(next);
                    WaitUntil(() => ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                    Check(captured.Crop.Left == 0 && ControllerField<ImageSnapshot>(controller, "currentSnapshot").Crop.Left > 24000, "Snapshot remains isolated across navigation");
                    SessionDo(viewer, w => w.State.Rotate(1));
                    click(next);
                    WaitUntil(() => ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                    Check(SessionRead(viewer, w => w.State.Rotation == 0 && !FindVisual<Button>(w, next).IsEnabled), "Switch resets transforms and final boundary");
                    const string copy = "CopyButton";
                    var copyExpected = ImagePipeline.Decode(ControllerField<ImageSnapshot>(controller, "currentSnapshot"), CancellationToken.None);
                    uint beforeCopy = GetClipboardSequenceNumber();
                    click(copy);
                    WaitUntil(() => GetClipboardSequenceNumber() != beforeCopy && !TransitionField<bool>(viewer, "copying"));
                    Check(SessionRead(viewer, w => TransitionField<string>(w, "noticeKey") == null && FindVisual<Button>(w, copy).IsEnabled), "Word controller copy completes silently and restores button");
                    Check(GetClipboardSequenceNumber() != beforeCopy, "Word controller copy writes new clipboard content");
                    CheckClipboardImage(copyExpected, "Word controller current snapshot:");
                    var pasteDocument = app.Documents.Add();
                    try {
                        pasteDocument.Range(0, 0).Paste();
                        Check(pasteDocument.InlineShapes.Count == 1, "Word pastes copied clipboard image into private test document");
                    }
                    finally { pasteDocument.Close(WordInterop.WdSaveOptions.wdDoNotSaveChanges); }
                    string after = document.WordOpenXML;
                    // Word regenerates its package thumbnail when the hidden test window is painted.
                    Check(DocumentContent(after) == DocumentContent(before) && document.Saved == saved, "Navigation preserves document content and save state");
                    last.Delete();
                    click(previous);
                    WaitUntil(() => ControllerField<ImageSnapshot>(controller, "currentSnapshot") != null);
                    click(next);
                    PumpViewer(500);
                    Check(ControllerField<ImageSnapshot>(controller, "currentSnapshot") == null && SessionRead(viewer, w => FindVisual<Button>(w, "RetryButton").IsVisible), "Deleted instance fails instead of remapping");
                    click(previous);
                    SessionDo(viewer, w => w.Close());
                    WaitUntil(() => ControllerField<ViewerSession>(controller, "viewer") == null);
                    Check(ControllerField<ViewerSession>(controller, "viewer") == null && ControllerField<System.Collections.IDictionary>(controller, "cache").Count == 0, "Close cancels requests and clears session cache");
                }
                finally { SessionClose(ControllerField<ViewerSession>(controller, "viewer")); SynchronizationContext.SetSynchronizationContext(previousContext); }
            }
        }
        private static string DocumentContent(string xml) {
            var package = System.Xml.Linq.XDocument.Parse(xml);
            System.Xml.Linq.XNamespace p = "http://schemas.microsoft.com/office/2006/xmlPackage";
            foreach (var part in System.Linq.Enumerable.ToArray(package.Root.Elements(p + "part"))) {
                if (((string)part.Attribute(p + "name")).StartsWith("/docProps/thumbnail", StringComparison.Ordinal)) {
                    part.Remove();
                }
            }

            return package.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
        }
    }
}