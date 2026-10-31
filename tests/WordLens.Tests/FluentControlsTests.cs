using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using WordLens.Viewer;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void FluentControlsTests(string previewDirectory) {
            RepositoryToolTipTests();
            LocateShortcutTests();
            var flags = BindingFlags.NonPublic | BindingFlags.Instance;
            var noticeKey = typeof(ViewerWindow).GetField("noticeKey", flags);
            var language = typeof(ViewerWindow).GetField("language", flags);
            var refresh = typeof(ViewerWindow).GetMethod("RefreshText", flags);
            foreach (string culture in new[] { "zh-CN", "en" }) {
                var window = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo(culture)) { AnimationOverride = false };
                try {
                    window.Show();
                    window.Width = 1000;
                    window.Height = 650;
                    language.SetValue(window, CultureInfo.GetCultureInfo(culture));
                    window.SetImage(TransitionBitmap());
                    window.SetIndex(1, 3);
                    window.UpdateLayout();
                    PumpViewer(30);
                    var bar = FindVisual<Border>(window, "NoticeBar");
                    var text = FindVisual<TextBlock>(window, "NoticeText");
                    var toolbar = FindVisual<Border>(window, "ToolbarSurface");
                    var copy = FindVisual<Button>(window, "CopyButton");
                    var locate = FindVisual<Button>(window, "LocateButton");
                    var toolbarNext = FindVisual<Button>(window, "ToolbarNextButton");
                    var locateGroup = (StackPanel)locate.Parent;
                    Check(locateGroup == toolbarNext.Parent && locateGroup.Children.IndexOf(locate) == locateGroup.Children.IndexOf(toolbarNext) + 1 &&
                        KeyboardNavigation.GetTabIndex(locate) == KeyboardNavigation.GetTabIndex(toolbarNext) + 1,
                        "Locate follows toolbar next in layout and tab order: " + culture);
                    Check(AutomationProperties.GetName(locate) == (culture == "zh-CN" ? "定位到原图 (L)" : "Locate image in document (L)") &&
                        Equals(locate.ToolTip, AutomationProperties.GetName(locate)) && locate.IsEnabled,
                        "Locate has localized accessible name and is enabled for displayed image: " + culture);
                    window.SetLoading();
                    Check(!locate.IsEnabled, "Locate disabled during image loading: " + culture);
                    var imageLoader = FindVisual<Image>(window, "ImageLoader");
                    var loaderRotation = (RotateTransform)imageLoader.RenderTransform;
                    var status = (TextBlock)typeof(ViewerWindow).GetField("status", flags).GetValue(window);
                    Check(imageLoader.Visibility == Visibility.Visible && loaderRotation.HasAnimatedProperties &&
                        imageLoader.Width == 48 && imageLoader.Height == 48 && status.Text == "" &&
                        status.Visibility == Visibility.Collapsed && FindVisual<Button>(window, "RetryButton").Visibility == Visibility.Collapsed,
                        "Image loading uses a large animated icon without status text or retry: " + culture);
                    Check(AutomationProperties.GetName(imageLoader) == (culture == "zh-CN" ? "正在加载图片…" : "Loading image…"),
                        "Image loader keeps a localized accessible name: " + culture);
                    window.SetError("InstanceInvalid");
                    Check(!locate.IsEnabled, "Locate disabled after image failure: " + culture);
                    Check(imageLoader.Visibility == Visibility.Collapsed && !loaderRotation.HasAnimatedProperties &&
                        status.Visibility == Visibility.Visible && status.Text.Length > 0 &&
                        FindVisual<Button>(window, "RetryButton").Visibility == Visibility.Visible,
                        "Image failure stops loader and displays error with retry: " + culture);
                    window.SetLoading();
                    Check(imageLoader.Visibility == Visibility.Visible && loaderRotation.HasAnimatedProperties && status.Text == "",
                        "Retry restarts loader and clears error text: " + culture);
                    window.SetImage(TransitionBitmap());
                    Check(imageLoader.Visibility == Visibility.Collapsed && !loaderRotation.HasAnimatedProperties &&
                        status.Visibility == Visibility.Collapsed,
                        "Image success stops loader and hides status: " + culture);
                    window.UpdateLayout();
                    PumpViewer(30);
                    var repository = FindVisual<Button>(window, "RepositoryButton");
                    var languageButton = FindVisual<Button>(window, "LanguageButton");
                    Check(FindVisual<Button>(window, "ApplicationInfoButton") == null, "Separate information button is removed");
                    string repositoryLabel = culture == "zh-CN" ? "GitHub 仓库" : "GitHub repository";
                    Check(repository.ToolTip as string == RepositoryInfo.ToolTip && AutomationProperties.GetName(repository) == repositoryLabel &&
                        ToolTipService.GetPlacement(repository) == System.Windows.Controls.Primitives.PlacementMode.Bottom,
                        "Repository button has localized name and version tooltip below: " + culture);
                    Check(repository.TranslatePoint(new Point(), window).X + repository.ActualWidth <= languageButton.TranslatePoint(new Point(), window).X &&
                        KeyboardNavigation.GetTabIndex(repository) == KeyboardNavigation.GetTabIndex(languageButton) + 1 &&
                        KeyboardNavigation.GetTabIndex(FindVisual<Button>(window, "PreviousButton")) == KeyboardNavigation.GetTabIndex(repository) + 1,
                        "Repository is leftmost in top controls and included in tab order: " + culture);
                    var dismiss = FindVisual<Button>(window, "DismissNoticeButton");
                    var number = (TextBlock)typeof(ViewerWindow).GetField("number", flags).GetValue(window);
                    var before = toolbar.TranslatePoint(new Point(), window);
                    Check(bar.Visibility == Visibility.Collapsed && number.Text == "2 / 3", "No notice or success message on normal preview: " + culture);
                    Check(((SolidColorBrush)toolbar.Background).Color.A == 166 && toolbar.Opacity == 1 && copy.Opacity == 1,
                        "Toolbar background has 35 percent transparency without fading content: " + culture);
                    Check(((SolidColorBrush)bar.Background).Color.A == 224,
                        "Error notice retains its original background opacity: " + culture);
                    Check(KeyboardNavigation.GetTabIndex(dismiss) == KeyboardNavigation.GetTabIndex(copy) + 1,
                        "Notice close follows existing toolbar actions: " + culture);
                    foreach (string error in new[] { "CopyFailed", "SettingsFailed", "SaveFailed", "RepositoryOpenFailed", "LocateFailed" }) {
                        noticeKey.SetValue(window, error);
                        refresh.Invoke(window, null);
                        window.UpdateLayout();
                        Check(bar.Visibility == Visibility.Visible && !string.IsNullOrEmpty(text.Text) && number.Text == "2 / 3",
                            "Error is separate from image counter: " + error + " " + culture);
                        Check(toolbar.TranslatePoint(new Point(), window) == before,
                            "Notice leaves toolbar anchored: " + error + " " + culture);
                        string original = text.Text;
                        refresh.Invoke(window, null);
                        Check(text.Text == original && bar.Visibility == Visibility.Visible, "Error persists on ordinary refresh: " + error);
                    }
                    Check(AutomationProperties.GetLiveSetting(text) == AutomationLiveSetting.Polite &&
                        AutomationProperties.GetName(dismiss) == (culture == "zh-CN" ? "关闭错误提示" : "Dismiss error message"),
                        "Notice has localized dismissal and independent live region: " + culture);
                    var otherCulture = culture == "zh-CN" ? "en" : "zh-CN";
                    string originalText = text.Text;
                    language.SetValue(window, CultureInfo.GetCultureInfo(otherCulture));
                    refresh.Invoke(window, null);
                    Check(text.Text != originalText && number.Text == "2 / 3", "Visible notice follows language change: " + culture);
                    language.SetValue(window, CultureInfo.GetCultureInfo(culture));
                    refresh.Invoke(window, null);
                    if (previewDirectory != null) {
                        Directory.CreateDirectory(previewDirectory);
                        foreach (double scale in new[] { 1.0, 1.5, 2.0 }) {
                            SaveControlPreview(window, previewDirectory, culture, scale);
                        }
                    }
                    window.Width = 400;
                    window.UpdateLayout();
                    Check(bar.ActualWidth <= 368 && text.ActualHeight > 0 && toolbar.ActualWidth <= 400 &&
                        dismiss.TranslatePoint(new Point(dismiss.ActualWidth, 0), window).X <= window.ActualWidth,
                        "Narrow preview wraps toolbar and keeps error close visible: " + culture);
                    if (previewDirectory != null) {
                        SaveControlPreview(window, previewDirectory, culture + "-narrow", 1);
                    }

                    dismiss.Focus();
                    dismiss.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    window.UpdateLayout();
                    Check(bar.Visibility == Visibility.Collapsed && noticeKey.GetValue(window) == null && window.IsVisible && copy.IsKeyboardFocused,
                        "Dismiss hides error, preserves viewer and restores visible focus: " + culture);
                    noticeKey.SetValue(window, "CopyFailed");
                    refresh.Invoke(window, null);
                    dismiss.Focus();
                    window.SetIndex(2, 3);
                    Check(bar.Visibility == Visibility.Collapsed && number.Text == "3 / 3" && copy.IsKeyboardFocused,
                        "Image change clears notice and leaves visible keyboard focus: " + culture);
                }
                finally {
                    window.Close();
                    PumpViewer(30);
                }
            }
        }

        private static void LocateShortcutTests() {
            var window = new ViewerWindow(IntPtr.Zero, CultureInfo.GetCultureInfo("en")) { AnimationOverride = false };
            try {
                window.Show();
                var flags = BindingFlags.NonPublic | BindingFlags.Instance;
                var handleKey = typeof(ViewerWindow).GetMethod("HandleKey", flags);
                var composing = typeof(ViewerWindow).GetField("composing", flags);
                int requests = 0;
                window.LocateRequested += () => requests++;
                KeyEventArgs Press(ModifierKeys modifiers = ModifierKeys.None) {
                    var key = new KeyEventArgs(Keyboard.PrimaryDevice, PresentationSource.FromVisual(window), 0, Key.L) {
                        RoutedEvent = Keyboard.PreviewKeyDownEvent
                    };
                    handleKey.Invoke(window, new object[] { key, modifiers });
                    return key;
                }
                Check(Press().Handled && requests == 0, "L does not locate while loading");
                window.SetError("InstanceInvalid");
                Check(Press().Handled && requests == 0, "L does not locate after image failure");
                window.SetImage(TransitionBitmap());
                window.SetIndex(1, 3, false);
                foreach (var modifiers in new[] { ModifierKeys.Control, ModifierKeys.Alt, ModifierKeys.Shift, ModifierKeys.Control | ModifierKeys.Shift }) {
                    Check(!Press(modifiers).Handled && requests == 0, "Modified L leaves locate untouched: " + modifiers);
                }
                composing.SetValue(window, true);
                Check(!Press().Handled && requests == 0, "IME composition suppresses L");
                composing.SetValue(window, false);
                Check(Press().Handled && requests == 1, "L dispatches locate for displayed image while index is pending");
                var locate = FindVisual<Button>(window, "LocateButton");
                Press();
                locate.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                Check(requests == 1 && !locate.IsEnabled && !FindVisual<Button>(window, "ToolbarNextButton").IsEnabled,
                    "Pending locate suppresses repeated L and button activation");
                window.CompleteLocate(false);
                Check(locate.IsEnabled && FindVisual<Button>(window, "ToolbarNextButton").IsEnabled, "Failed locate restores keyboard and button availability");
                locate.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                Check(requests == 2, "Button and L dispatch the same locate request");
                window.AnimationOverride = true;
                window.CompleteLocate(true);
                Check(window.IsClosing && Press().Handled && requests == 2 && !locate.IsEnabled, "Closing suppresses L after successful locate");
            }
            finally {
                window.CloseImmediately();
                PumpViewer(30);
            }
        }

        private static void SaveControlPreview(ViewerWindow window, string directory, string name, double scale) {
            window.UpdateLayout();
            var bitmap = new RenderTargetBitmap((int)Math.Ceiling(window.ActualWidth * scale),
                (int)Math.Ceiling(window.ActualHeight * scale), 96 * scale, 96 * scale, PixelFormats.Pbgra32);
            bitmap.Render(window);
            var encoder = new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(bitmap));
            using (var output = File.Create(Path.Combine(directory, name + "-" + scale.ToString(CultureInfo.InvariantCulture) + ".png"))) {
                encoder.Save(output);
            }
        }
    }
}