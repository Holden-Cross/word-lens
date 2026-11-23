using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Resources;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Media.Effects;
using System.Windows.Media.Imaging;
using WordLens.Core;

namespace WordLens.Viewer {
    public sealed partial class ViewerWindow : Window {
        private readonly ResourceManager resources = new ResourceManager("WordLens.Viewer.Strings", typeof(ViewerWindow).Assembly);
        private CultureInfo language;
        private readonly CultureInfo automaticLanguage;
        private string preference;
        private readonly IntPtr sourceHandle;
        private readonly Grid canvas = new Grid { Background = Brushes.Transparent, ClipToBounds = true, Name = "ImageCanvas" };
        private readonly Border picture = new Border { Name = "Picture", Cursor = GrabCursors.Grab, HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
        private readonly Border mask = new Border { Background = Brushes.Black, Opacity = .5 };
        // Canvas measures the full bitmap without constraining it to the viewport.
        // A Grid clips oversized children during layout, before the render transform scales them down.
        private readonly Canvas imageHost = new Canvas();
        private readonly ScaleTransform pictureScale = new ScaleTransform();
        private readonly RotateTransform pictureRotation = new RotateTransform();
        private readonly ScaleTransform pictureDpi = new ScaleTransform();
        private readonly TranslateTransform pictureOffset = new TranslateTransform();
        private readonly Grid entranceLayer = new Grid();
        private readonly Image image = new Image { Stretch = Stretch.Fill };
        private readonly StackPanel messages = new StackPanel { HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
        private readonly TextBlock status = new TextBlock { Foreground = Brushes.White, FontSize = 18, TextWrapping = TextWrapping.Wrap, MaxWidth = 600, TextAlignment = TextAlignment.Center };
        private readonly Image imageLoader = TablerIcons.Create("loader", 48);
        private readonly RotateTransform imageLoaderRotation = new RotateTransform();
        private readonly TextBlock number = new TextBlock {
            Foreground = Brushes.White,
            FontSize = 14,
            VerticalAlignment = VerticalAlignment.Center,
            Effect = new DropShadowEffect { Color = Colors.Black, Opacity = 1, ShadowDepth = 0, BlurRadius = 2 }
        };
        private readonly Image indexLoader = TablerIcons.Create("loader", 16);
        private readonly RotateTransform indexLoaderRotation = new RotateTransform();
        private readonly TextBlock percent = new TextBlock { Foreground = Brushes.White, MinWidth = 62, TextAlignment = TextAlignment.Center, VerticalAlignment = VerticalAlignment.Center };
        private readonly StackPanel bottom = new StackPanel { HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(16, 12, 16, 30) };
        private readonly WrapPanel groups = new WrapPanel { HorizontalAlignment = HorizontalAlignment.Center };
        private readonly Dictionary<string, Button> buttons = new Dictionary<string, Button>();
        private readonly PreviewState state = new PreviewState();
        private readonly CancellationTokenSource exportCancellation = new CancellationTokenSource();
        private BitmapSource bitmap;
        private bool entranceStarted, closed, dragging, saving, copying, composing, locating, locateClose;
        private Point lastPointer;
        private double dpiX = 1, dpiY = 1;
        private bool monitorLayoutPending, monitorPlacementPending;
        private int index, count = 1;
        private int activeOperations;
        private TaskCompletionSource<bool> operationsCompleted;
        internal Task WaitForOperationsAsync() => activeOperations == 0 ? Task.CompletedTask : operationsCompleted.Task;
        internal void ReleaseSessionCallbacks() {
            NavigateRequested = null;
            RetryRequested = null;
            SaveRequested = null;
            CopyRequested = null;
            LocateRequested = null;
            ClosingStarted = null;
            BeforeFinalClose = null;
            CloseTargetRequested = null;
            CloseTargetRequestedAsync = null;
            BeforeFinalCloseAsync = null;
            TransitionMeasured = null;
            FirstImageRendered = null;
        }
        private void StartOperation() {
            if (activeOperations++ == 0) {
                operationsCompleted = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            }
        }
        private void EndOperation() {
            if (--activeOperations == 0) {
                operationsCompleted.TrySetResult(true);
            }
        }
        private bool imageLoading = true;
        private string statusKey, noticeKey;
        public event Action<int> NavigateRequested;
        public event Action RetryRequested;
        public event Action SaveRequested;
        public event Action CopyRequested;
        public event Action LocateRequested;
        public event Action ClosingStarted;
        public event Action BeforeFinalClose;
        public Func<Rect?> CloseTargetRequested {
            get; set;
        }
        public bool IsClosing => closing || closed;
        public PreviewState State => state;
        public CultureInfo InterfaceLanguage => language;
        public ViewerWindow(IntPtr sourceHandle, CultureInfo language) : this(sourceHandle, language, null) { }
        public ViewerWindow(IntPtr sourceHandle, CultureInfo language, Rect? initialBounds) {
            this.initialBounds = initialBounds;
            this.sourceHandle = sourceHandle;
            Resources.MergedDictionaries.Add(new ResourceDictionary {
                Source = new Uri("/WordLens.Viewer;component/FluentPopupResources.xaml", UriKind.Relative)
            });
            Resources.MergedDictionaries.Add(new ResourceDictionary {
                Source = new Uri("/WordLens.Viewer;component/FluentViewerResources.xaml", UriKind.Relative)
            });
            automaticLanguage = LanguageSettings.Match(language);
            preference = LanguageSettings.Read();
            this.language = preference == "auto" ? automaticLanguage : CultureInfo.GetCultureInfo(preference);
            Title = "WordLens";
            WindowStyle = WindowStyle.None;
            ResizeMode = ResizeMode.NoResize;
            Cursor = Cursors.Arrow;
            AllowsTransparency = true;
            Background = Brushes.Transparent;
            ShowInTaskbar = false;
            Topmost = false;
            if (SystemParameters.ClientAreaAnimation) {
                mask.Opacity = 0;
            }

            var layers = new Grid();
            layers.Children.Add(mask);
            layers.Children.Add(canvas);
            RenderOptions.SetBitmapScalingMode(image, BitmapScalingMode.Fant);
            picture.Child = image;
            picture.Background = Checkerboard();
            picture.Visibility = Visibility.Collapsed;
            imageHost.Children.Add(picture);
            var pictureTransform = new TransformGroup();
            pictureTransform.Children.Add(pictureScale);
            pictureTransform.Children.Add(pictureRotation);
            pictureTransform.Children.Add(pictureDpi);
            pictureTransform.Children.Add(pictureOffset);
            imageHost.RenderTransformOrigin = new Point(.5, .5);
            imageHost.RenderTransform = pictureTransform;
            entranceLayer.Children.Add(imageHost);
            canvas.Children.Add(entranceLayer);
            canvas.Children.Add(transitionCanvas);
            imageLoader.Name = "ImageLoader";
            imageLoader.RenderTransformOrigin = new Point(.5, .5);
            imageLoader.RenderTransform = imageLoaderRotation;
            imageLoader.Visibility = Visibility.Collapsed;
            messages.Children.Add(imageLoader);
            messages.Children.Add(status);
            messages.Children.Add(MakeButton("Retry", "refresh", () => RetryRequested?.Invoke(), 36));
            canvas.Children.Add(messages);
            var close = MakeButton("Close", "x", Close, 44);
            var languageButton = MakeButton("Language", "language", ShowLanguage, 44);
            languageButton.Margin = new Thickness(0, 0, 8, 0);
            var repositoryButton = MakeButton("Repository", "brand-github", OpenRepository, 44);
            repositoryButton.Margin = new Thickness(0, 0, 8, 0);
            var topRight = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right, VerticalAlignment = VerticalAlignment.Top };
            topRight.Children.Add(repositoryButton);
            topRight.Children.Add(languageButton);
            topRight.Children.Add(close);
            var previous = MakeButton("Previous", "chevron-left", () => NavigateRequested?.Invoke(-1), 44);
            previous.HorizontalAlignment = HorizontalAlignment.Left;
            previous.VerticalAlignment = VerticalAlignment.Center;
            var next = MakeButton("Next", "chevron-right", () => NavigateRequested?.Invoke(1), 44);
            next.HorizontalAlignment = HorizontalAlignment.Right;
            next.VerticalAlignment = VerticalAlignment.Center;
            KeyboardNavigation.SetTabIndex(close, 0);
            KeyboardNavigation.SetTabIndex(languageButton, 1);
            KeyboardNavigation.SetTabIndex(repositoryButton, 2);
            KeyboardNavigation.SetTabIndex(previous, 3);
            KeyboardNavigation.SetTabIndex(next, 4);
            layers.Children.Add(topRight);
            layers.Children.Add(previous);
            layers.Children.Add(next);
            AddGroup(MakeButton("ToolbarPrevious", "chevron-left", () => NavigateRequested?.Invoke(-1)), MakeButton("ToolbarNext", "chevron-right", () => NavigateRequested?.Invoke(1)), MakeButton("Locate", "focus-2", RequestLocate));
            AddGroup(MakeButton("ZoomOut", "minus", () => Zoom(-1)), percent, MakeButton("ZoomIn", "plus", () => Zoom(1)));
            AddGroup(MakeButton("Fit", "arrows-maximize", () => Transform(state.Fit)), MakeButton("Actual", "zoom-reset", () => Transform(state.ActualSize)));
            AddGroup(MakeButton("Counterclockwise", "rotate", () => Rotate(-1)), MakeButton("Clockwise", "rotate-clockwise", () => Rotate(1)));
            AddGroup(MakeButton("Save", "download", () => SaveRequested?.Invoke()), MakeButton("Copy", "copy", () => CopyRequested?.Invoke()));
            int tabIndex = 5;
            foreach (string key in new[] { "ToolbarPrevious", "ToolbarNext", "Locate", "ZoomOut", "ZoomIn", "Fit", "Actual", "Counterclockwise", "Clockwise", "Save", "Copy" }) {
                KeyboardNavigation.SetTabIndex(buttons[key], tabIndex++);
            }

            var position = new StackPanel {
                Orientation = Orientation.Horizontal,
                HorizontalAlignment = HorizontalAlignment.Center,
                Margin = new Thickness(0, 0, 0, 12)
            };
            indexLoader.Name = "IndexLoader";
            indexLoader.Margin = new Thickness(6, 0, 0, 0);
            indexLoader.VerticalAlignment = VerticalAlignment.Center;
            indexLoader.RenderTransformOrigin = new Point(.5, .5);
            indexLoader.RenderTransform = indexLoaderRotation;
            indexLoader.Visibility = Visibility.Collapsed;
            position.Children.Add(number);
            position.Children.Add(indexLoader);
            bottom.Children.Add(CreateNoticeBar(tabIndex));
            bottom.Children.Add(position);
            bottom.Children.Add(new Border { Name = "ToolbarSurface", HorizontalAlignment = HorizontalAlignment.Center, Style = (Style)Resources["ViewerPanel"], Padding = new Thickness(12, 4, 12, 4), Child = groups });
            layers.Children.Add(bottom);
            controlLayers.Add(topRight);
            controlLayers.Add(previous);
            controlLayers.Add(next);
            controlLayers.Add(bottom);
            Content = layers;
            AutomationProperties.SetLiveSetting(status, AutomationLiveSetting.Polite);
            AutomationProperties.SetLiveSetting(number, AutomationLiveSetting.Polite);
            AutomationProperties.SetName(image, Text("CroppedImage"));
            // Keep the image canvas full-screen; only the floating controls cover the image.
            SizeChanged += (s, e) => {
                double edge = ActualWidth < 700 ? 16 : 40;
                topRight.Margin = new Thickness(edge);
                previous.Margin = new Thickness(edge, 0, 0, 0);
                next.Margin = new Thickness(0, 0, edge, 0);
                groups.MaxWidth = Math.Max(100, ActualWidth - 80);
                noticeBar.MaxWidth = Math.Max(0, Math.Min(560, ActualWidth - 32));
            };
            canvas.SizeChanged += (s, e) => UpdateViewport();
            canvas.MouseWheel += (s, e) => {
                if (bitmap == null) {
                    return;
                }

                Zoom(e.Delta / 120.0);
                e.Handled = true;
            };
            canvas.MouseLeftButtonDown += (s, e) => {
                if (IsClosing || IsButtonSource(e.OriginalSource as DependencyObject)) {
                    return;
                }

                PressCanvas(e.GetPosition(canvas));
                e.Handled = true;
            };
            canvas.QueryCursor += (s, e) => {
                if (IsButtonSource(e.OriginalSource as DependencyObject)) {
                    return;
                }
                e.Cursor = dragging ? GrabCursors.Grabbing : IsPictureAt(Mouse.GetPosition(canvas)) ? GrabCursors.Grab : Cursors.Arrow;
                e.Handled = true;
            };
            canvas.MouseMove += (s, e) => { if (!dragging) { return; } var p = e.GetPosition(canvas); state.Pan((p.X - lastPointer.X) * dpiX, (p.Y - lastPointer.Y) * dpiY); lastPointer = p; ApplyTransform(); };
            canvas.MouseLeftButtonUp += (s, e) => EndDrag();
            canvas.LostMouseCapture += (s, e) => EndDrag();
            Deactivated += (s, e) => EndDrag();
            TextCompositionManager.AddPreviewTextInputStartHandler(this, (s, e) => composing = true);
            TextCompositionManager.AddPreviewTextInputHandler(this, (s, e) => composing = false);
            PreviewKeyDown += KeyCommand;
            Closing += AnimateClosing;
            SourceInitialized += (s, e) => { var helper = new WindowInteropHelper(this); helper.Owner = sourceHandle; HwndSource.FromHwnd(helper.Handle).AddHook(WindowMessage); PlaceOnMonitor(); };
            DpiChanged += (s, e) => { EndDrag(); QueueMonitorLayout(sourceHandle != IntPtr.Zero); };
            Loaded += (s, e) => {
                if (!entranceStarted && !IsClosing) {
                    entranceStarted = true;
                    mask.Opacity = .5;
                    if (AnimationsEnabled) {
                        mask.BeginAnimation(OpacityProperty, EntranceAnimation(0, .5));
                    }
                }
                close.Focus();
            };
            Closed += (s, e) => { CompositionTarget.Rendering -= MeasureFirstImage; closed = true; CancelViewAnimation(); SetIndexLoading(false); SetLoaderLoading(imageLoader, imageLoaderRotation, false); EndDrag(); ResetPictureEntrance(); mask.BeginAnimation(OpacityProperty, null); exportCancellation.Cancel(); image.Source = null; bitmap = null; CloseTargetRequested = null; };
            RefreshText();
            UpdateButtons();
        }
        private Button MakeButton(string key, string icon, Action action, double size = 36) {
            var button = new Button {
                Content = TablerIcons.Create(icon, size == 44 ? 24 : 20),
                Width = size,
                Height = size,
                Style = (Style)Resources[size == 44 ? "ViewerCircleButton" : "ViewerButton"],
                Name = key + "Button"
            };
            ToolTipService.SetPlacementTarget(button, button);
            ToolTipService.SetPlacement(button,
                key == "Close" || key == "Language" || key == "Repository"
                    ? System.Windows.Controls.Primitives.PlacementMode.Bottom
                    : System.Windows.Controls.Primitives.PlacementMode.Top);
            button.Click += (s, e) => { action(); e.Handled = true; };
            button.PreviewMouseWheel += (s, e) => e.Handled = true;
            button.PreviewMouseLeftButtonDown += (s, e) => EndDrag();
            buttons.Add(key, button);
            return button;
        }
        private void AddGroup(params UIElement[] controls) {
            var group = new StackPanel { Orientation = Orientation.Horizontal };
            foreach (var control in controls) {
                group.Children.Add(control);
            }

            groups.Children.Add(group);
        }
        private string Text(string key) => resources.GetString(key, language) ?? resources.GetString(key, CultureInfo.GetCultureInfo("en")) ?? "";
        private void RefreshText() {
            foreach (var pair in buttons) {
                string key = pair.Key == "ToolbarPrevious" ? "Previous" : pair.Key == "ToolbarNext" ? "Next" : pair.Key;
                string text = Text(key);
                pair.Value.ToolTip = pair.Key == "Repository" ? RepositoryInfo.ToolTip : text;
                AutomationProperties.SetName(pair.Value, text);
            }
            AutomationProperties.SetName(image, Text("CroppedImage"));
            status.Text = statusKey == null ? "" : Text(statusKey);
            status.Visibility = statusKey == null ? Visibility.Collapsed : Visibility.Visible;
            AutomationProperties.SetName(imageLoader, Text("Loading"));
            SetLoaderLoading(imageLoader, imageLoaderRotation, imageLoading);
            number.Text = string.Format(CultureInfo.CurrentCulture, Text("Position"), index + 1, count);
            RefreshNotice();

            UpdatePercent();
        }
        public void SetIndex(int current, int total, bool ready = true) {
            if (IsClosing) {
                return;
            }
            index = current;
            count = total;
            SetIndexLoading(!ready);
            noticeKey = null;
            RefreshText();
            UpdateButtons();
        }
        private void SetIndexLoading(bool loading) {
            SetLoaderLoading(indexLoader, indexLoaderRotation, loading);
        }
        private static void SetLoaderLoading(Image loader, RotateTransform rotation, bool loading) {
            if (loading == (loader.Visibility == Visibility.Visible)) {
                return;
            }
            loader.Visibility = loading ? Visibility.Visible : Visibility.Collapsed;
            rotation.BeginAnimation(RotateTransform.AngleProperty, loading
                ? CreateLoaderAnimation()
                : null);
        }
        private static DoubleAnimationUsingKeyFrames CreateLoaderAnimation() {
            var animation = new DoubleAnimationUsingKeyFrames {
                Duration = TimeSpan.FromMilliseconds(1440),
                RepeatBehavior = RepeatBehavior.Forever
            };
            for (int frame = 0; frame < 12; frame++) {
                animation.KeyFrames.Add(new DiscreteDoubleKeyFrame(frame * 30,
                    KeyTime.FromTimeSpan(TimeSpan.FromMilliseconds(frame * 120))));
            }
            return animation;
        }
        public void SetLoading() {
            if (IsClosing) {
                return;
            }

            EndDrag();
            CancelViewAnimation();
            ChangePresentation(false);
            ClearPictureEntrance();
            if (loadingStarted) {
                initialBounds = null;
            }
            loadingStarted = true;
            bitmap = null;
            image.Source = null;
            picture.Visibility = Visibility.Collapsed;
            imageLoading = true;
            statusKey = null;
            messages.Visibility = Visibility.Visible;
            noticeKey = null;
            RefreshText();
            UpdateButtons();
        }
        public void SetImage(BitmapSource source) {
            if (IsClosing) {
                return;
            }

            CancelViewAnimation();
            ChangePresentation(false);
            ClearPictureEntrance();
            bitmap = source;
            image.Source = source;
            UpdateDpi();
            state.Reset(source.PixelWidth, source.PixelHeight, Math.Max(1, canvas.ActualWidth * dpiX), Math.Max(1, canvas.ActualHeight * dpiY));
            picture.Opacity = 0;
            picture.Visibility = Visibility.Visible;
            imageLoading = false;
            statusKey = null;
            status.Text = "";
            status.Visibility = Visibility.Collapsed;
            SetLoaderLoading(imageLoader, imageLoaderRotation, false);
            messages.Visibility = Visibility.Collapsed;
            picture.LayoutUpdated += PictureLayoutReady;
            ApplyTransform();
            UpdateButtons();
        }
        public void SetError(string code) {
            if (IsClosing) {
                return;
            }

            EndDrag();
            CancelViewAnimation();
            ChangePresentation(false);
            ClearPictureEntrance();
            image.Source = null;
            bitmap = null;
            picture.Visibility = Visibility.Collapsed;
            messages.Visibility = Visibility.Visible;
            imageLoading = false;
            statusKey = code == "InstanceInvalid" ? "InstanceInvalid" : "LoadFailed";
            RefreshText();
            UpdateButtons();
            ChangePresentation(true);
        }
        private void UpdateButtons() {
            buttons["ToolbarPrevious"].IsEnabled = buttons["Previous"].IsEnabled = !locating && index > 0;
            buttons["ToolbarNext"].IsEnabled = buttons["Next"].IsEnabled = !locating && index >= 0 && index < count - 1;
            foreach (string key in new[] { "ZoomOut", "ZoomIn", "Fit", "Actual", "Counterclockwise", "Clockwise" }) {
                buttons[key].IsEnabled = bitmap != null;
            }

            buttons["ZoomOut"].IsEnabled = bitmap != null && state.CanZoomOut;
            buttons["ZoomIn"].IsEnabled = bitmap != null && state.CanZoomIn;
            buttons["Save"].IsEnabled = bitmap != null && !saving;
            buttons["Copy"].IsEnabled = bitmap != null && !copying;
            buttons["Retry"].Visibility = statusKey != null ? Visibility.Visible : Visibility.Collapsed;
            buttons["Locate"].IsEnabled = bitmap != null && !locating && !IsClosing;
        }
        private void RequestLocate() {
            if (IsClosing || locating || bitmap == null || LocateRequested == null) {
                return;
            }
            locating = true;
            EndDrag();
            UpdateButtons();
            LocateRequested.Invoke();
        }
        internal void CompleteLocate(bool success) {
            if (IsClosing) {
                return;
            }
            locating = false;
            UpdateButtons();
            if (success) {
                locateClose = true;
                Close();
            }
            else {
                noticeKey = "LocateFailed";
                RefreshText();
            }
        }
        private void UpdatePercent() {
            percent.Text = bitmap == null ? "—" : state.Scale < .0001 ? state.Scale.ToString("0.###E+0", CultureInfo.CurrentCulture) + " ×" : state.Scale.ToString("0.##%", CultureInfo.CurrentCulture);
            AutomationProperties.SetName(percent, percent.Text);
        }
        private void Transform(Action action, int rotationDelta = 0) {
            if (bitmap == null || IsClosing) {
                return;
            }
            ResetPictureEntrance();
            double angle = viewAnimation == null ? state.Rotation : targetPictureAngle;
            action();
            if (AnimationsEnabled) {
                AnimateView(angle + rotationDelta);
                UpdatePercent();
            }
            else {
                ApplyTransform();
            }
            UpdateButtons();
        }
        private void Zoom(double steps) => Transform(() => state.Zoom(steps));
        private void Rotate(int direction) => Transform(() => state.Rotate(direction), direction * 90);
        private static bool IsButtonSource(DependencyObject source) {
            while (source != null) {
                if (source is System.Windows.Controls.Primitives.ButtonBase) {
                    return true;
                }
                source = source is Visual ? VisualTreeHelper.GetParent(source) : LogicalTreeHelper.GetParent(source);
            }
            return false;
        }
        private bool IsPictureAt(Point point) {
            if (bitmap == null || IsClosing) {
                return false;
            }
            // During entrance the visible image has its own animated transform.
            var target = transitionPicture ?? picture;
            if (target.ActualWidth <= 0 || target.ActualHeight <= 0 || !target.IsArrangeValid) {
                return false;
            }
            var local = canvas.TranslatePoint(point, target);
            const double tolerance = 1e-7;
            return local.X >= -tolerance && local.X <= target.ActualWidth + tolerance &&
                local.Y >= -tolerance && local.Y <= target.ActualHeight + tolerance;
        }
        private void PressCanvas(Point point) {
            if (IsClosing || dragging) {
                return;
            }
            if (!IsPictureAt(point)) {
                Close();
                return;
            }
            ResetPictureEntrance();
            if (viewAnimation != null) {
                ApplyTransform();
            }
            lastPointer = point;
            dragging = canvas.CaptureMouse();
            if (dragging) {
                canvas.Cursor = GrabCursors.Grabbing;
                canvas.ForceCursor = true;
            }
            RefreshPointer();
        }
        private void UpdateDpi() {
            var matrix = PresentationSource.FromVisual(this)?.CompositionTarget?.TransformToDevice ?? Matrix.Identity;
            dpiX = matrix.M11;
            dpiY = matrix.M22;
        }
        private void UpdateViewport() {
            double previousDpiX = dpiX, previousDpiY = dpiY;
            UpdateDpi();
            double width = canvas.ActualWidth * dpiX, height = canvas.ActualHeight * dpiY;
            if (Math.Abs(state.ViewWidth - width) < .01 && Math.Abs(state.ViewHeight - height) < .01 &&
                previousDpiX == dpiX && previousDpiY == dpiY) {
                return;
            }
            ViewportChanging();
            state.Resize(width, height);
            ApplyTransform();
        }
        private void ApplyTransform() {
            if (bitmap == null) {
                return;
            }

            picture.Width = bitmap.PixelWidth;
            picture.Height = bitmap.PixelHeight;
            Canvas.SetLeft(picture, (canvas.ActualWidth - picture.Width) / 2);
            Canvas.SetTop(picture, (canvas.ActualHeight - picture.Height) / 2);
            pictureDpi.ScaleX = 1 / dpiX;
            pictureDpi.ScaleY = 1 / dpiY;
            SetDisplayedView(state.Scale, state.Rotation, TargetPictureOffset);
            UpdatePercent();
            RefreshPointer();
        }
        internal void RefreshPointer() {
            if (!closed && IsActive && IsMouseOver) {
                Mouse.UpdateCursor();
            }
        }
        private void EndDrag() {
            dragging = false;
            canvas.ForceCursor = false;
            canvas.ClearValue(CursorProperty);
            if (canvas.IsMouseCaptured) {
                canvas.ReleaseMouseCapture();
            }

            RefreshPointer();
        }
        private void KeyCommand(object sender, KeyEventArgs e) {
            HandleKey(e, Keyboard.Modifiers);
        }
        private void HandleKey(KeyEventArgs e, ModifierKeys modifiers) {
            if (IsClosing) {
                e.Handled = true;
                return;
            }
            if (e.Key == Key.Escape) {
                e.Handled = true;
                Close();
                return;
            }
            if (locating) {
                e.Handled = true;
                return;
            }
            if (composing || e.Key == Key.ImeProcessed || e.Key == Key.DeadCharProcessed) {
                return;
            }

            string key = null;
            if (modifiers == ModifierKeys.Control && e.Key == Key.S) {
                key = "Save";
            }
            else if (modifiers == ModifierKeys.Control && e.Key == Key.C) {
                key = "Copy";
            }
            else if (modifiers == ModifierKeys.None || modifiers == ModifierKeys.Shift) {
                switch (e.Key) {
                    case Key.Left:
                        if (modifiers == ModifierKeys.None) {
                            key = "Previous";
                        }

                        break;
                    case Key.Right:
                        if (modifiers == ModifierKeys.None) {
                            key = "Next";
                        }

                        break;
                    case Key.Add:
                    case Key.OemPlus:
                        key = "ZoomIn";
                        break;
                    case Key.Subtract:
                    case Key.OemMinus:
                        if (modifiers == ModifierKeys.None) {
                            key = "ZoomOut";
                        }

                        break;
                    case Key.F:
                        if (modifiers == ModifierKeys.None) {
                            key = "Fit";
                        }

                        break;
                    case Key.L:
                        if (modifiers == ModifierKeys.None) {
                            key = "Locate";
                        }

                        break;
                    case Key.D1:
                    case Key.NumPad1:
                        if (modifiers == ModifierKeys.None) {
                            key = "Actual";
                        }

                        break;
                    case Key.R:
                        key = modifiers == ModifierKeys.Shift ? "Counterclockwise" : "Clockwise";
                        break;
                }
            }
            if (key != null) {
                e.Handled = true;
                if (buttons[key].IsEnabled) {
                    buttons[key].RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                }
            }
        }
        private void OpenRepository() {
            try {
                Process.Start(new ProcessStartInfo("https://github.com/Holden-Cross/word-lens") { UseShellExecute = true })?.Dispose();
            }
            catch (Exception ex) when (ex is System.ComponentModel.Win32Exception || ex is InvalidOperationException) {
                noticeKey = "RepositoryOpenFailed";
                RefreshText();
            }
        }
        private void ShowLanguage() {
            var menu = new ContextMenu {
                Style = (Style)Resources["FluentLanguageMenu"],
                Placement = System.Windows.Controls.Primitives.PlacementMode.Custom,
                CustomPopupPlacementCallback = (popupSize, targetSize, offset) => new[]
                {
                    new System.Windows.Controls.Primitives.CustomPopupPlacement(
                        new Point(targetSize.Width - popupSize.Width + 6, targetSize.Height),
                        System.Windows.Controls.Primitives.PopupPrimaryAxis.Horizontal)
                }
            };
            foreach (string value in new[] { "auto", "zh-CN", "en" }) {
                var item = new MenuItem { Header = Text(value == "auto" ? "FollowWord" : value == "zh-CN" ? "Chinese" : "English"), IsCheckable = true, IsChecked = preference == value };
                item.Click += (s, e) => {
                    try {
                        LanguageSettings.Write(value);
                        preference = value;
                        language = value == "auto" ? automaticLanguage : CultureInfo.GetCultureInfo(value);
                        RefreshText();
                    }
                    catch (Exception ex) when (ex is System.IO.IOException || ex is UnauthorizedAccessException) { noticeKey = "SettingsFailed"; RefreshText(); }
                };
                menu.Items.Add(item);
            }
            buttons["Language"].ContextMenu = menu;
            menu.PlacementTarget = buttons["Language"];
            menu.IsOpen = true;
        }
        public async void CopySnapshot(ImageSnapshot snapshot) {
            if (IsClosing || !buttons["Copy"].IsEnabled || snapshot == null) {
                return;
            }

            copying = true;
            StartOperation();
            EndDrag();
            UpdateButtons();
            var token = exportCancellation.Token;
            try {
                var content = await Task.Run(() => ClipboardService.Prepare(snapshot, token), token).ConfigureAwait(false);
                using (content) {
                    await Dispatcher.InvokeAsync(() => {
                        token.ThrowIfCancellationRequested();
                        if (IsClosing) {
                            return;
                        }

                        Clipboard.SetDataObject(content.Data, true);
                        noticeKey = null;
                        RefreshText();
                    });
                }
            }
            catch (OperationCanceledException) { }
            catch (Exception) { await Dispatcher.InvokeAsync(() => { if (!IsClosing) { noticeKey = "CopyFailed"; RefreshText(); } }); }
            finally { await Dispatcher.InvokeAsync(() => { copying = false; if (!IsClosing) { UpdateButtons(); } EndOperation(); }); }
        }
        public async void SaveSnapshot(ImageSnapshot snapshot, string documentName, bool untitled, int imageNumber) {
            if (IsClosing || saving) {
                return;
            }

            saving = true;
            StartOperation();
            EndDrag();
            UpdateButtons();
            var token = exportCancellation.Token;
            try {
                bool retry;
                do {
                    retry = false;
                    var dialog = new SaveFileDialog { Title = Text("SaveTitle"), Filter = Text("SaveFilter"), FileName = ExportService.FileName(documentName, untitled, imageNumber, language.Name == "zh-CN"), DefaultExt = ".png", AddExtension = true, OverwritePrompt = true };
                    if (dialog.ShowDialog(this) != true) {
                        break;
                    }

                    string path = dialog.FileName;
                    bool jpeg = dialog.FilterIndex == 2;
                    try {
                        await Task.Run(() => ExportService.Save(snapshot, path, jpeg, token), token);
                        if (!IsClosing) {
                            noticeKey = null;
                            RefreshText();
                        }
                    }
                    catch (OperationCanceledException) { break; }
                    catch (Exception) {
                        if (!IsClosing) {
                            retry = System.Windows.Forms.MessageBox.Show(new WindowOwner(new WindowInteropHelper(this).Handle), Text("SaveFailed"), Text("SaveTitle"), System.Windows.Forms.MessageBoxButtons.RetryCancel, System.Windows.Forms.MessageBoxIcon.Error) == System.Windows.Forms.DialogResult.Retry;
                        }
                    }
                } while (retry && !IsClosing);
            }
            catch (Exception) { if (!IsClosing) { noticeKey = "SaveFailed"; RefreshText(); } }
            finally {
                saving = false;
                EndOperation();
                if (!IsClosing) {
                    UpdateButtons();
                }
            }
        }
        private void PictureLayoutReady(object sender, EventArgs e) {
            if (IsClosing || !IsLoaded || bitmap == null || !picture.IsArrangeValid || canvas.ActualWidth <= 0 || canvas.ActualHeight <= 0 || picture.ActualWidth <= 0 || picture.ActualHeight <= 0) {
                return;
            }

            picture.LayoutUpdated -= PictureLayoutReady;
            picture.Opacity = 1;
            RefreshPointer();
            StartPictureEntrance();
        }
        private void PlaceOnMonitor() {
            if (closed) {
                return;
            }

            var monitor = MonitorFromWindow(sourceHandle, 2);
            var info = new MonitorInfo { Size = Marshal.SizeOf(typeof(MonitorInfo)) };
            if (GetMonitorInfo(monitor, ref info)) {
                var handle = new WindowInteropHelper(this).Handle;
                if (!GetWindowRect(handle, out RectNative current) || current.Left != info.Monitor.Left || current.Top != info.Monitor.Top ||
                    current.Right != info.Monitor.Right || current.Bottom != info.Monitor.Bottom) {
                    SetWindowPos(handle, IntPtr.Zero, info.Monitor.Left, info.Monitor.Top,
                        info.Monitor.Right - info.Monitor.Left, info.Monitor.Bottom - info.Monitor.Top, 0x0014);
                }
            }

            // WPF processes WM_DPICHANGED after our hook; finish its measure/arrange
            // before using the new TransformToDevice or starting a picture animation.
            UpdateLayout();
            UpdateViewport();
            MeasureDpi();
        }
        private void QueueMonitorLayout(bool reposition) {
            if (closed) {
                return;
            }
            monitorPlacementPending |= reposition;
            if (monitorLayoutPending) {
                return;
            }
            monitorLayoutPending = true;
            Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Loaded, new Action(() => {
                monitorLayoutPending = false;
                bool place = monitorPlacementPending;
                monitorPlacementPending = false;
                if (closed) {
                    return;
                }
                if (place) {
                    PlaceOnMonitor();
                }
                else {
                    // Ownerless standalone hosts can explicitly resize their
                    // windows. WPF owns their DPI size; keep that chosen size.
                    UpdateLayout();
                    UpdateViewport();
                    MeasureDpi();
                }
            }));
        }
        [Conditional("DEBUG")]
        private void MeasureDpi() {
            var handle = new WindowInteropHelper(this).Handle;
            TransitionMeasured?.Invoke(string.Format(CultureInfo.InvariantCulture,
                "ViewerDpi Context={0:X} Native={1} Wpf={2:F3},{3:F3} Viewport={4:F1},{5:F1}",
                GetWindowDpiAwarenessContext(handle).ToInt64(), GetDpiForWindow(handle), dpiX, dpiY,
                canvas.ActualWidth * dpiX, canvas.ActualHeight * dpiY));
        }
        private IntPtr WindowMessage(IntPtr hwnd, int message, IntPtr wParam, IntPtr lParam, ref bool handled) {
            if (message == 0x007e || message == 0x02e0) {
                QueueMonitorLayout(message == 0x007e || sourceHandle != IntPtr.Zero);
            }
            return IntPtr.Zero;
        }
        private static Brush Checkerboard() {
            var group = new DrawingGroup();
            group.Children.Add(new GeometryDrawing(Brushes.LightGray, null, new RectangleGeometry(new Rect(0, 0, 16, 16))));
            group.Children.Add(new GeometryDrawing(Brushes.WhiteSmoke, null, new RectangleGeometry(new Rect(0, 0, 8, 8))));
            group.Children.Add(new GeometryDrawing(Brushes.WhiteSmoke, null, new RectangleGeometry(new Rect(8, 8, 8, 8))));
            return new DrawingBrush(group) { TileMode = TileMode.Tile, ViewportUnits = BrushMappingMode.Absolute, Viewport = new Rect(0, 0, 16, 16) };
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct RectNative {
            public int Left, Top, Right, Bottom;
        }
        private sealed class WindowOwner : System.Windows.Forms.IWin32Window {
            public IntPtr Handle {
                get;
            }
            public WindowOwner(IntPtr handle) {
                Handle = handle;
            }
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct MonitorInfo {
            public int Size; public RectNative Monitor, Work; public uint Flags;
        }
        [DllImport("user32.dll")] private static extern IntPtr MonitorFromWindow(IntPtr window, uint flags);
        [DllImport("user32.dll", CharSet = CharSet.Auto)] private static extern bool GetMonitorInfo(IntPtr monitor, ref MonitorInfo info);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int width, int height, uint flags);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hwnd, out RectNative rect);
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern IntPtr GetWindowDpiAwarenessContext(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr window);
        [DllImport("user32.dll")] private static extern bool IsWindowEnabled(IntPtr window);
    }
}