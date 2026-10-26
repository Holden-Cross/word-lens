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
                    var repository = FindVisual<Button>(window, "RepositoryButton");
                    var languageButton = FindVisual<Button>(window, "LanguageButton");
                    Check(FindVisual<Button>(window, "ApplicationInfoButton") == null, "Separate information button is removed");
                    string repositoryLabel = culture == "zh-CN" ? "GitHub 仓库" : "GitHub repository";
                    Check(repository.ToolTip as string == "WordLens v" + typeof(ViewerWindow).Assembly.GetName().Version.ToString(3) && AutomationProperties.GetName(repository) == repositoryLabel &&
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
                    foreach (string error in new[] { "CopyFailed", "SettingsFailed", "SaveFailed", "RepositoryOpenFailed" }) {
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