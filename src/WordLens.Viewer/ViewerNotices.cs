using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Media;

namespace WordLens.Viewer {
    public sealed partial class ViewerWindow {
        private readonly Border noticeBar = new Border {
            Name = "NoticeBar",
            Visibility = Visibility.Collapsed,
            MaxWidth = 560,
            HorizontalAlignment = HorizontalAlignment.Center,
            Margin = new Thickness(0, 0, 0, 12),
            Padding = new Thickness(12, 8, 8, 8)
        };
        private readonly TextBlock noticeText = new TextBlock {
            Name = "NoticeText",
            Foreground = Brushes.White,
            FontSize = 13,
            TextWrapping = TextWrapping.Wrap,
            VerticalAlignment = VerticalAlignment.Center,
            Margin = new Thickness(10, 0, 8, 0)
        };

        private Border CreateNoticeBar(int tabIndex) {
            noticeBar.Style = (Style)Resources["ViewerNoticePanel"];
            var content = new Grid();
            content.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            content.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            content.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            var error = new Border {
                Width = 20,
                Height = 20,
                CornerRadius = new CornerRadius(10),
                Background = new SolidColorBrush(Color.FromRgb(196, 43, 28)),
                VerticalAlignment = VerticalAlignment.Center,
                Child = new System.Windows.Shapes.Path {
                    Data = Geometry.Parse("M 10,5 L 10,11 M 10,14 L 10,15"),
                    Stroke = Brushes.White,
                    StrokeThickness = 2,
                    IsHitTestVisible = false
                }
            };
            var dismiss = MakeButton("DismissNotice", "x", () => {
                noticeKey = null;
                RefreshText();
            });
            System.Windows.Input.KeyboardNavigation.SetTabIndex(dismiss, tabIndex);
            Grid.SetColumn(noticeText, 1);
            Grid.SetColumn(dismiss, 2);
            content.Children.Add(error);
            content.Children.Add(noticeText);
            content.Children.Add(dismiss);
            noticeBar.Child = content;
            AutomationProperties.SetLiveSetting(noticeText, AutomationLiveSetting.Polite);
            return noticeBar;
        }

        private void RefreshNotice() {
            string text = noticeKey == null ? "" : Text(noticeKey);
            bool changed = noticeText.Text != text;
            noticeText.Text = text;
            // Both dismissal and normal operation completion can hide a focused close button.
            if (noticeKey == null && noticeBar.IsKeyboardFocusWithin) {
                (buttons["Copy"].IsEnabled ? buttons["Copy"] : buttons["Close"]).Focus();
            }
            noticeBar.Visibility = noticeKey == null ? Visibility.Collapsed : Visibility.Visible;
            if (changed && noticeKey != null) {
                var peer = UIElementAutomationPeer.FromElement(noticeText)
                    ?? UIElementAutomationPeer.CreatePeerForElement(noticeText);
                peer?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);
            }
        }
    }
}