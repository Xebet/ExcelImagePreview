using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using System.Windows.Media.Animation;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using ExcelImagePreview.Imaging;
using ExcelImagePreview.Interop;
using ExcelImagePreview.Settings;
using Forms = System.Windows.Forms;

namespace ExcelImagePreview.UI;

internal sealed class PreviewOverlayWindow : Window
{
    private const int MaxDecodedCacheCount = 5;
    private const double DragPanThresholdDip = 3.5;

    private readonly PreviewGallery _gallery;
    private readonly PreviewSettings _settings;
    private readonly IntPtr _excelOwnerHwnd;
    private readonly System.Drawing.Rectangle _targetBounds;
    private readonly bool _isWindowed;
    private readonly Dictionary<int, DecodedImage> _decodedCache = new Dictionary<int, DecodedImage>();
    private readonly LinkedList<int> _lruOrder = new LinkedList<int>();

    private readonly Grid _rootGrid;
    private readonly Border _backdropBorder;
    private readonly Grid _imageStage;
    private readonly Border _imageFrame;
    private readonly Image _imageControl;
    private readonly ScaleTransform _scaleTransform;
    private readonly TranslateTransform _translateTransform;

    private readonly Grid _leftNavZone;
    private readonly Border _leftNavPill;
    private readonly Grid _rightNavZone;
    private readonly Border _rightNavPill;

    private readonly Border _captionPill;
    private readonly TextBlock _captionText;
    private readonly Button _closeButton;

    private readonly Border _bottomToolbar;
    private readonly StackPanel _toolbarPanel;
    private readonly Button _zoomInButton;
    private readonly Button _zoomOutButton;
    private readonly Button _prevButton;
    private readonly Button _nextButton;
    private readonly Button _downloadButton;
    private readonly Button _percentageButton;
    private readonly TextBlock _percentageText;

    private readonly Border _toastPill;
    private readonly TextBlock _toastText;
    private readonly DispatcherTimer _toastTimer;

    private double _dpiScaleX = 1.0;
    private double _dpiScaleY = 1.0;
    private int _currentIndex;
    private int _loadGeneration;
    private DecodedImage? _currentDecoded;
    private double _zoom = 1.0;
    private double _panX;
    private double _panY;

    private bool _backdropPressed;
    private Point _backdropDownPoint;
    private bool _imagePressed;
    private bool _isPanningImage;
    private Point _imageDownPoint;
    private Point _panStartOffset;
    private bool _hasBeenActivated;
    private bool _isShowingDialog;
    private bool _restoreExcelFocusOnClose = true;
    private volatile bool _isClosing;

    internal PreviewOverlayWindow(
        PreviewGallery gallery,
        PreviewSettings settings,
        IntPtr excelOwnerHwnd,
        System.Drawing.Rectangle? overrideBounds = null,
        bool? overrideIsWindowed = null)
    {
        _gallery = gallery ?? throw new ArgumentNullException(nameof(gallery));
        _settings = (settings ?? new PreviewSettings()).Clone();
        _settings.Normalize();
        _excelOwnerHwnd = excelOwnerHwnd;
        _currentIndex = gallery.StartIndex;

        if (overrideBounds.HasValue)
        {
            _targetBounds = overrideBounds.Value;
            _isWindowed = overrideIsWindowed ?? false;
        }
        else
        {
            (_targetBounds, _isWindowed) = ResolveTargetPlacement(_settings.MonitorMode, excelOwnerHwnd);
            if (overrideIsWindowed.HasValue)
            {
                _isWindowed = overrideIsWindowed.Value;
            }
        }

        var (scaleX, scaleY) = NativeMethods.GetMonitorDpiScale(_targetBounds);
        _dpiScaleX = scaleX;
        _dpiScaleY = scaleY;

        Title = "ExcelImagePreview";
        WindowStyle = WindowStyle.None;
        AllowsTransparency = true;
        ResizeMode = ResizeMode.NoResize;
        ShowInTaskbar = false;
        Topmost = true;
        Focusable = true;
        Background = Brushes.Transparent;
        UseLayoutRounding = true;
        SnapsToDevicePixels = true;

        Left = _targetBounds.Left / _dpiScaleX;
        Top = _targetBounds.Top / _dpiScaleY;
        Width = _targetBounds.Width / _dpiScaleX;
        Height = _targetBounds.Height / _dpiScaleY;

        var isCompactWidth = Width < 760.0;
        var edgeInset = isCompactWidth ? 16.0 : 24.0;
        var bottomMargin = isCompactWidth ? 16.0 : 22.0;
        var navZoneWidth = Math.Max(68.0, Math.Min(160.0, Math.Round(Width * 0.14)));
        var navTopInset = isCompactWidth ? 64.0 : 80.0;
        var navBottomInset = isCompactWidth ? 92.0 : 104.0;
        var cornerRadius = _isWindowed ? 8.0 : 0.0;

        _rootGrid = new Grid
        {
            ClipToBounds = true,
            Opacity = 0.0
        };

        var backdropAlpha = (byte)Math.Round(_settings.BackdropOpacity * 255.0);
        _backdropBorder = new Border
        {
            Background = new SolidColorBrush(Color.FromArgb(backdropAlpha, 0, 0, 0)),
            CornerRadius = new CornerRadius(cornerRadius),
            BorderBrush = _isWindowed
                ? CreateFrozenBrush(Color.FromArgb(0x24, 0xFF, 0xFF, 0xFF))
                : Brushes.Transparent,
            BorderThickness = _isWindowed ? new Thickness(1) : new Thickness(0),
            IsHitTestVisible = true
        };
        _backdropBorder.MouseLeftButtonDown += OnBackdropMouseLeftButtonDown;
        _backdropBorder.MouseLeftButtonUp += OnBackdropMouseLeftButtonUp;
        _rootGrid.Children.Add(_backdropBorder);

        _scaleTransform = new ScaleTransform(1.0, 1.0);
        _translateTransform = new TranslateTransform(0.0, 0.0);
        var transformGroup = new TransformGroup();
        transformGroup.Children.Add(_scaleTransform);
        transformGroup.Children.Add(_translateTransform);

        _imageControl = new Image
        {
            Stretch = Stretch.Fill,
            SnapsToDevicePixels = true,
            UseLayoutRounding = true
        };
        RenderOptions.SetBitmapScalingMode(_imageControl, BitmapScalingMode.HighQuality);

        _imageFrame = new Border
        {
            Child = _imageControl,
            RenderTransformOrigin = new Point(0.5, 0.5),
            RenderTransform = transformGroup,
            Cursor = Cursors.Hand
        };
        _imageFrame.MouseLeftButtonDown += OnImageMouseLeftButtonDown;
        _imageFrame.MouseMove += OnImageMouseMove;
        _imageFrame.MouseLeftButtonUp += OnImageMouseLeftButtonUp;

        // Host inside an unconstrained centered 0x0 Canvas so oversized images
        // are never pre-clipped by WPF Grid layout before RenderTransform scaling.
        var unconstrainedHost = new Canvas
        {
            Width = 0,
            Height = 0,
            HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Center
        };
        unconstrainedHost.Children.Add(_imageFrame);

        _imageStage = new Grid
        {
            ClipToBounds = true,
            Background = null
        };
        _imageStage.Children.Add(unconstrainedHost);
        _rootGrid.Children.Add(_imageStage);

        // Proximity-revealed left (<) and right (>) zones
        (_leftNavZone, _leftNavPill) = BuildProximityNavZone(isLeft: true, navZoneWidth, edgeInset, navTopInset, navBottomInset);
        (_rightNavZone, _rightNavPill) = BuildProximityNavZone(isLeft: false, navZoneWidth, edgeInset, navTopInset, navBottomInset);
        _rootGrid.Children.Add(_leftNavZone);
        _rootGrid.Children.Add(_rightNavZone);

        // Top-left subtle caption pill (click-through so non-image clicks still close)
        _captionText = new TextBlock
        {
            Foreground = new SolidColorBrush(Color.FromArgb(0xE0, 0xF5, 0xF7, 0xFA)),
            FontFamily = new FontFamily("Segoe UI, Microsoft YaHei UI"),
            FontSize = 12.5,
            VerticalAlignment = VerticalAlignment.Center
        };
        _captionPill = new Border
        {
            HorizontalAlignment = HorizontalAlignment.Left,
            VerticalAlignment = VerticalAlignment.Top,
            Margin = new Thickness(edgeInset, edgeInset, 0, 0),
            Padding = new Thickness(12, 6, 12, 6),
            CornerRadius = new CornerRadius(14),
            Background = CreateFrozenBrush(Color.FromArgb(0xB3, 0x1C, 0x1D, 0x21)),
            BorderBrush = CreateFrozenBrush(Color.FromArgb(0x26, 0xFF, 0xFF, 0xFF)),
            BorderThickness = new Thickness(1),
            IsHitTestVisible = false,
            Child = _captionText
        };
        _rootGrid.Children.Add(_captionPill);

        // Top-right close button (×)
        _closeButton = BuildCircularButton(
            PreviewIcons.CreateCloseIcon(),
            size: 40,
            hoverColor: Color.FromArgb(0xD9, 0xDC, 0x38, 0x38),
            tooltip: "关闭预览 (Esc)",
            restingColor: Color.FromArgb(0xCC, 0x1C, 0x1D, 0x21),
            restingBorderColor: Color.FromArgb(0x29, 0xFF, 0xFF, 0xFF));
        _closeButton.HorizontalAlignment = HorizontalAlignment.Right;
        _closeButton.VerticalAlignment = VerticalAlignment.Top;
        _closeButton.Margin = new Thickness(0, edgeInset - 2, edgeInset, 0);
        _closeButton.Click += (_, _) => ClosePreview();
        _rootGrid.Children.Add(_closeButton);

        // Bottom-center unified minimalist toolbar: 放大、缩小 | 上一张、下一张 | 下载图片 | 百分比
        _zoomInButton = BuildCircularButton(
            PreviewIcons.CreateZoomInIcon(),
            size: 36,
            hoverColor: Color.FromArgb(0x28, 0xFF, 0xFF, 0xFF),
            tooltip: "放大 (+)");
        _zoomInButton.Click += (_, _) => ZoomIn();

        _zoomOutButton = BuildCircularButton(
            PreviewIcons.CreateZoomOutIcon(),
            size: 36,
            hoverColor: Color.FromArgb(0x28, 0xFF, 0xFF, 0xFF),
            tooltip: "缩小 (-)");
        _zoomOutButton.Click += (_, _) => ZoomOut();

        _prevButton = BuildCircularButton(
            PreviewIcons.CreatePreviousIcon(),
            size: 36,
            hoverColor: Color.FromArgb(0x28, 0xFF, 0xFF, 0xFF),
            tooltip: "上一张 (←)");
        _prevButton.Click += (_, _) => NavigatePrevious();

        _nextButton = BuildCircularButton(
            PreviewIcons.CreateNextIcon(),
            size: 36,
            hoverColor: Color.FromArgb(0x28, 0xFF, 0xFF, 0xFF),
            tooltip: "下一张 (→)");
        _nextButton.Click += (_, _) => NavigateNext();

        _downloadButton = BuildCircularButton(
            PreviewIcons.CreateDownloadIcon(),
            size: 36,
            hoverColor: Color.FromArgb(0x28, 0xFF, 0xFF, 0xFF),
            tooltip: "下载图片 (Ctrl+S)");
        _downloadButton.Click += (_, _) => DownloadCurrentImage();

        _percentageText = new TextBlock
        {
            Text = "100%",
            Foreground = CreateFrozenBrush(Color.FromRgb(0xF5, 0xF7, 0xFA)),
            FontFamily = new FontFamily("Segoe UI, Microsoft YaHei UI"),
            FontSize = 13,
            FontWeight = FontWeights.Medium,
            VerticalAlignment = VerticalAlignment.Center,
            HorizontalAlignment = HorizontalAlignment.Center
        };
        _percentageButton = BuildPercentageToolbarButton(_percentageText);
        _percentageButton.Click += (_, _) => ToggleActualOrFit();

        _toolbarPanel = new StackPanel
        {
            Orientation = Orientation.Horizontal,
            VerticalAlignment = VerticalAlignment.Center
        };
        _toolbarPanel.Children.Add(_zoomInButton);
        _toolbarPanel.Children.Add(_zoomOutButton);
        _toolbarPanel.Children.Add(BuildToolbarDivider());
        _toolbarPanel.Children.Add(_prevButton);
        _toolbarPanel.Children.Add(_nextButton);
        _toolbarPanel.Children.Add(BuildToolbarDivider());
        _toolbarPanel.Children.Add(_downloadButton);
        _toolbarPanel.Children.Add(BuildToolbarDivider());
        _toolbarPanel.Children.Add(_percentageButton);

        _bottomToolbar = new Border
        {
            HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Bottom,
            Margin = new Thickness(0, 0, 0, bottomMargin),
            Height = 46,
            CornerRadius = new CornerRadius(23),
            Padding = new Thickness(8, 0, 10, 0),
            Background = CreateFrozenBrush(Color.FromArgb(0xD9, 0x1C, 0x1D, 0x21)),
            BorderBrush = CreateFrozenBrush(Color.FromArgb(0x29, 0xFF, 0xFF, 0xFF)),
            BorderThickness = new Thickness(1),
            Child = _toolbarPanel
        };
        _bottomToolbar.MouseLeftButtonDown += (_, e) => e.Handled = true;
        _bottomToolbar.MouseLeftButtonUp += (_, e) => e.Handled = true;
        _rootGrid.Children.Add(_bottomToolbar);

        // Transient feedback toast above bottom toolbar
        _toastText = new TextBlock
        {
            Foreground = CreateFrozenBrush(Colors.White),
            FontFamily = new FontFamily("Segoe UI, Microsoft YaHei UI"),
            FontSize = 12.5
        };
        _toastPill = new Border
        {
            HorizontalAlignment = HorizontalAlignment.Center,
            VerticalAlignment = VerticalAlignment.Bottom,
            Margin = new Thickness(0, 0, 0, bottomMargin + 56.0),
            Padding = new Thickness(14, 7, 14, 7),
            CornerRadius = new CornerRadius(15),
            Background = CreateFrozenBrush(Color.FromArgb(0xE6, 0x1C, 0x1D, 0x21)),
            BorderBrush = CreateFrozenBrush(Color.FromArgb(0x33, 0xFF, 0xFF, 0xFF)),
            BorderThickness = new Thickness(1),
            Opacity = 0.0,
            Visibility = Visibility.Collapsed,
            IsHitTestVisible = false,
            Child = _toastText
        };
        _rootGrid.Children.Add(_toastPill);

        _toastTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(1.8) };
        _toastTimer.Tick += (_, _) =>
        {
            _toastTimer.Stop();
            AnimateOpacity(_toastPill, 0.0, 180, collapseOnZero: true);
        };

        Content = _rootGrid;

        SourceInitialized += OnSourceInitialized;
        Loaded += OnWindowLoaded;
        SizeChanged += (_, _) => UpdateRootClip();
        Activated += (_, _) => _hasBeenActivated = true;
        Deactivated += OnWindowDeactivated;
        PreviewKeyDown += OnWindowPreviewKeyDown;
        PreviewMouseWheel += OnWindowPreviewMouseWheel;
        Closed += OnWindowClosed;
    }

    internal double CurrentZoom => _zoom;
    internal string PercentageText => _percentageText.Text;
    internal int CurrentIndex => _currentIndex;
    internal int TotalCount => _gallery.Count;
    internal bool CanGoPrevious => _currentIndex > 0;
    internal bool CanGoNext => _currentIndex + 1 < _gallery.Count;
    internal bool IsLeftNavActive => _leftNavZone.Visibility == Visibility.Visible;
    internal bool IsRightNavActive => _rightNavZone.Visibility == Visibility.Visible;
    internal double CurrentPanX => _panX;
    internal double CurrentPanY => _panY;
    internal bool IsImageCheckerboardActive => _imageFrame.Background is DrawingBrush;
    internal bool IsWindowedMode => _isWindowed;
    internal double BackdropCornerRadius => _backdropBorder.CornerRadius.TopLeft;
    internal bool IsPercentageInsideBottomToolbar =>
        ReferenceEquals(_percentageButton.Parent, _toolbarPanel) &&
        ReferenceEquals(_toolbarPanel.Parent, _bottomToolbar);

    internal void SimulateDeactivated() => OnWindowDeactivated(this, EventArgs.Empty);

    internal void InvokeZoomIn() => ZoomIn();
    internal void InvokeZoomOut() => ZoomOut();
    internal void InvokeNext() => NavigateNext();
    internal void InvokePrevious() => NavigatePrevious();
    internal void InvokeToggleActualOrFit() => ToggleActualOrFit();
    internal void InvokeCloseButton() => ClosePreview();

    internal void SimulateBackdropClick()
    {
        if (ActualWidth <= 0 || ActualHeight <= 0)
        {
            return;
        }

        ClosePreview();
    }

    internal void SimulateImageDoubleClick()
    {
        if (_imagePressed)
        {
            _imagePressed = false;
            _isPanningImage = false;
        }

        ClosePreview();
    }

    internal void SimulateLeftNavZoneClick()
    {
        if (IsLeftNavActive)
        {
            NavigatePrevious();
        }
    }

    internal void SimulateRightNavZoneClick()
    {
        if (IsRightNavActive)
        {
            NavigateNext();
        }
    }

    internal void SimulateImagePan(double dxDip, double dyDip)
    {
        _panX += dxDip;
        _panY += dyDip;
        ApplyTransformAndLabel();
    }

    internal void SimulateWheelZoom(int delta, double offsetFromCenterX = 0, double offsetFromCenterY = 0, bool anchorCursor = false)
    {
        if (_currentDecoded is null || delta == 0)
        {
            return;
        }

        var oldZoom = _zoom;
        var newZoom = ViewportCalculator.ZoomByWheelDelta(oldZoom, delta);
        if (Math.Abs(newZoom - oldZoom) < 1e-6)
        {
            return;
        }

        if (anchorCursor)
        {
            (_panX, _panY) = ViewportCalculator.ComputePanForZoomAroundOffset(
                offsetFromCenterX,
                offsetFromCenterY,
                oldZoom,
                newZoom,
                _panX,
                _panY);
        }
        else
        {
            var ratio = newZoom / oldZoom;
            _panX *= ratio;
            _panY *= ratio;
        }

        _zoom = newZoom;
        ApplyTransformAndLabel();
    }

    internal static void SaveImageBytesToFile(string filePath, byte[] rawBytes)
    {
        if (string.IsNullOrWhiteSpace(filePath))
        {
            throw new ArgumentException("File path is required.", nameof(filePath));
        }

        if (rawBytes is null || rawBytes.Length == 0)
        {
            throw new ArgumentException("Image bytes cannot be empty.", nameof(rawBytes));
        }

        File.WriteAllBytes(filePath, rawBytes);
    }

    internal Rect GetRenderedImageBoundsDip()
    {
        UpdateLayout();
        if (_imageFrame.ActualWidth <= 0 || _imageFrame.ActualHeight <= 0)
        {
            return Rect.Empty;
        }

        return _imageFrame
            .TransformToAncestor(this)
            .TransformBounds(new Rect(0, 0, _imageFrame.ActualWidth, _imageFrame.ActualHeight));
    }

    internal void SetNavArrowsVisibleForSnapshot(bool visible)
    {
        var opacity = visible ? 1.0 : 0.0;
        if (CanGoPrevious)
        {
            _leftNavPill.BeginAnimation(OpacityProperty, null);
            _leftNavPill.Opacity = opacity;
        }

        if (CanGoNext)
        {
            _rightNavPill.BeginAnimation(OpacityProperty, null);
            _rightNavPill.Opacity = opacity;
        }
    }

    internal bool HandleKeyInput(Key key, ModifierKeys modifiers = ModifierKeys.None, Key systemKey = Key.None)
    {
        switch (key)
        {
            case Key.System when systemKey == Key.F4:
            case Key.Escape:
                ClosePreview();
                return true;
            case Key.Left:
                NavigatePrevious();
                return true;
            case Key.Right:
                NavigateNext();
                return true;
            case Key.Add:
            case Key.OemPlus:
                ZoomIn();
                return true;
            case Key.Subtract:
            case Key.OemMinus:
                ZoomOut();
                return true;
            case Key.D0:
            case Key.NumPad0:
                SetZoomActualSize();
                return true;
            case Key.F:
                SetZoomFitWindow();
                return true;
            case Key.S when (modifiers & ModifierKeys.Control) == ModifierKeys.Control:
                DownloadCurrentImage();
                return true;
            default:
                return false;
        }
    }

    internal void CloseForHostShutdown()
    {
        _restoreExcelFocusOnClose = false;
        ClosePreview();
    }

    private void OnSourceInitialized(object? sender, EventArgs e)
    {
        var hwndSource = PresentationSource.FromVisual(this) as HwndSource;
        if (hwndSource is not null && hwndSource.Handle != IntPtr.Zero)
        {
            NativeMethods.SetWindowPos(
                hwndSource.Handle,
                NativeMethods.HwndTopMost,
                _targetBounds.Left,
                _targetBounds.Top,
                _targetBounds.Width,
                _targetBounds.Height,
                NativeMethods.SwpShowWindow);
        }
    }

    private void OnWindowLoaded(object sender, RoutedEventArgs e)
    {
        var source = PresentationSource.FromVisual(this);
        if (source?.CompositionTarget is not null)
        {
            var m = source.CompositionTarget.TransformToDevice;
            if (m.M11 > 0.1 && m.M22 > 0.1)
            {
                _dpiScaleX = m.M11;
                _dpiScaleY = m.M22;
            }
        }

        UpdateRootClip();
        AnimateOpacity(_rootGrid, 1.0, 120);
        UpdateNavUiState();
        LoadImageAtIndex(_currentIndex);

        var hwndSource = PresentationSource.FromVisual(this) as HwndSource;
        if (hwndSource is not null && hwndSource.Handle != IntPtr.Zero)
        {
            NativeMethods.SetForegroundWindow(hwndSource.Handle);
        }

        Activate();
        Keyboard.Focus(this);
        Focus();
    }

    private void OnWindowDeactivated(object? sender, EventArgs e)
    {
        if (_hasBeenActivated && !_isShowingDialog && !_isClosing)
        {
            _restoreExcelFocusOnClose = false;
            ClosePreview();
        }
    }

    private void OnWindowClosed(object? sender, EventArgs e)
    {
        _toastTimer.Stop();
        _imageControl.Source = null;
        _decodedCache.Clear();
        _lruOrder.Clear();
        _gallery.Dispose();

        if (_restoreExcelFocusOnClose &&
            _excelOwnerHwnd != IntPtr.Zero &&
            NativeMethods.IsWindow(_excelOwnerHwnd))
        {
            NativeMethods.SetForegroundWindow(_excelOwnerHwnd);
        }
    }

    private void OnWindowPreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (HandleKeyInput(e.Key, Keyboard.Modifiers, e.SystemKey))
        {
            e.Handled = true;
        }
    }

    private void OnWindowPreviewMouseWheel(object sender, MouseWheelEventArgs e)
    {
        if (_currentDecoded is null || e.Delta == 0)
        {
            return;
        }

        var oldZoom = _zoom;
        var newZoom = ViewportCalculator.ZoomByWheelDelta(oldZoom, e.Delta);
        if (Math.Abs(newZoom - oldZoom) < 1e-6)
        {
            e.Handled = true;
            return;
        }

        // Anchor around cursor when pointer is over the image; otherwise zoom around viewport center.
        var posInImage = e.GetPosition(_imageFrame);
        var isOverImage = posInImage.X >= 0 &&
                          posInImage.Y >= 0 &&
                          posInImage.X <= _imageFrame.ActualWidth &&
                          posInImage.Y <= _imageFrame.ActualHeight;

        if (isOverImage)
        {
            var stagePos = e.GetPosition(_imageStage);
            var centerX = _imageStage.ActualWidth / 2.0;
            var centerY = _imageStage.ActualHeight / 2.0;
            (_panX, _panY) = ViewportCalculator.ComputePanForZoomAroundOffset(
                stagePos.X - centerX,
                stagePos.Y - centerY,
                oldZoom,
                newZoom,
                _panX,
                _panY);
        }
        else
        {
            var ratio = newZoom / oldZoom;
            _panX *= ratio;
            _panY *= ratio;
        }

        _zoom = newZoom;
        ApplyTransformAndLabel();
        e.Handled = true;
    }

    private void OnBackdropMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        _backdropPressed = true;
        _backdropDownPoint = e.GetPosition(_rootGrid);
    }

    private void OnBackdropMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
    {
        if (!_backdropPressed)
        {
            return;
        }

        _backdropPressed = false;
        var upPoint = e.GetPosition(_rootGrid);
        if (Math.Abs(upPoint.X - _backdropDownPoint.X) <= 5.0 &&
            Math.Abs(upPoint.Y - _backdropDownPoint.Y) <= 5.0)
        {
            ClosePreview();
        }
    }

    private void OnImageMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        _backdropPressed = false;
        e.Handled = true;

        if (e.ClickCount >= 2)
        {
            _imagePressed = false;
            _isPanningImage = false;
            if (_imageFrame.IsMouseCaptured)
            {
                _imageFrame.ReleaseMouseCapture();
            }

            ClosePreview();
            return;
        }

        _imagePressed = true;
        _isPanningImage = false;
        _imageDownPoint = e.GetPosition(_imageStage);
        _panStartOffset = new Point(_panX, _panY);
        _imageFrame.CaptureMouse();
    }

    private void OnImageMouseMove(object sender, MouseEventArgs e)
    {
        if (!_imagePressed)
        {
            return;
        }

        var current = e.GetPosition(_imageStage);
        var dx = current.X - _imageDownPoint.X;
        var dy = current.Y - _imageDownPoint.Y;

        if (!_isPanningImage && (Math.Abs(dx) > DragPanThresholdDip || Math.Abs(dy) > DragPanThresholdDip))
        {
            _isPanningImage = true;
            _imageFrame.Cursor = Cursors.SizeAll;
        }

        if (_isPanningImage)
        {
            _panX = _panStartOffset.X + dx;
            _panY = _panStartOffset.Y + dy;
            ApplyTransformAndLabel();
        }
    }

    private void OnImageMouseLeftButtonUp(object sender, MouseButtonEventArgs e)
    {
        e.Handled = true;
        _imagePressed = false;
        _isPanningImage = false;
        _imageFrame.Cursor = Cursors.Hand;

        if (_imageFrame.IsMouseCaptured)
        {
            _imageFrame.ReleaseMouseCapture();
        }
    }

    private void LoadImageAtIndex(int index)
    {
        if (index < 0 || index >= _gallery.Count)
        {
            return;
        }

        _currentIndex = index;
        var generation = Interlocked.Increment(ref _loadGeneration);
        UpdateNavUiState();

        var item = _gallery.Items[index];
        _captionText.Text = $"{item.DisplayLabel}  ·  {index + 1} / {_gallery.Count}";

        if (TryGetCachedDecoded(index, out var cached))
        {
            DisplayDecodedImage(cached!);
            PrefetchAdjacent(index);
            return;
        }

        Task.Run(() =>
        {
            if (_isClosing || Dispatcher.HasShutdownStarted)
            {
                return;
            }

            var decoded = DecodeItem(item);
            if (_isClosing || Dispatcher.HasShutdownStarted)
            {
                return;
            }

            try
            {
                Dispatcher.BeginInvoke(new Action(() =>
                {
                    if (_isClosing || generation != Volatile.Read(ref _loadGeneration))
                    {
                        return;
                    }

                    if (decoded is null)
                    {
                        _currentDecoded = null;
                        _imageControl.Source = null;
                        ShowToast("无法解码此图片");
                        return;
                    }

                    StoreInCache(index, decoded);
                    DisplayDecodedImage(decoded);
                    PrefetchAdjacent(index);
                }));
            }
            catch
            {
            }
        });
    }

    private void DisplayDecodedImage(DecodedImage decoded)
    {
        _currentDecoded = decoded;

        var dipWidth = decoded.PixelWidth / _dpiScaleX;
        var dipHeight = decoded.PixelHeight / _dpiScaleY;

        _imageControl.Width = dipWidth;
        _imageControl.Height = dipHeight;
        _imageControl.Source = decoded.Source;

        Canvas.SetLeft(_imageFrame, -dipWidth / 2.0);
        Canvas.SetTop(_imageFrame, -dipHeight / 2.0);

        _imageFrame.Background = decoded.HasTransparentPixels
            ? CreateSubtleCheckerboardBrush()
            : Brushes.Transparent;

        var (physW, physH) = GetEffectiveScreenPhysicalSize();
        _zoom = ViewportCalculator.ComputeInitialZoom(
            decoded.PixelWidth,
            decoded.PixelHeight,
            physW,
            physH,
            _dpiScaleX,
            _dpiScaleY);

        _panX = 0.0;
        _panY = 0.0;
        ApplyTransformAndLabel();
    }

    private void PrefetchAdjacent(int index)
    {
        PrefetchSingle(index + 1);
        PrefetchSingle(index - 1);
    }

    private void PrefetchSingle(int index)
    {
        if (index < 0 || index >= _gallery.Count || _decodedCache.ContainsKey(index))
        {
            return;
        }

        var item = _gallery.Items[index];
        Task.Run(() =>
        {
            if (_isClosing || Dispatcher.HasShutdownStarted)
            {
                return;
            }

            var decoded = DecodeItem(item);
            if (decoded is null || _isClosing || Dispatcher.HasShutdownStarted)
            {
                return;
            }

            try
            {
                Dispatcher.BeginInvoke(new Action(() =>
                {
                    if (!_isClosing)
                    {
                        StoreInCache(index, decoded);
                    }
                }));
            }
            catch
            {
            }
        });
    }

    private static DecodedImage? DecodeItem(PreviewImageItem item)
    {
        try
        {
            var bytes = item.GetRawBytes();
            return ImageDecoder.TryDecode(bytes);
        }
        catch
        {
            return null;
        }
    }

    private bool TryGetCachedDecoded(int index, out DecodedImage? decoded)
    {
        if (_decodedCache.TryGetValue(index, out var found))
        {
            _lruOrder.Remove(index);
            _lruOrder.AddLast(index);
            decoded = found;
            return true;
        }

        decoded = null;
        return false;
    }

    private void StoreInCache(int index, DecodedImage decoded)
    {
        if (_decodedCache.ContainsKey(index))
        {
            _lruOrder.Remove(index);
        }
        else if (_decodedCache.Count >= MaxDecodedCacheCount && _lruOrder.First is not null)
        {
            var oldest = _lruOrder.First.Value;
            _lruOrder.RemoveFirst();
            _decodedCache.Remove(oldest);
        }

        _decodedCache[index] = decoded;
        _lruOrder.AddLast(index);
    }

    private void ApplyTransformAndLabel()
    {
        _scaleTransform.ScaleX = _zoom;
        _scaleTransform.ScaleY = _zoom;
        _translateTransform.X = _panX;
        _translateTransform.Y = _panY;
        _percentageText.Text = ViewportCalculator.FormatPercentage(_zoom);
    }

    private void ZoomIn()
    {
        if (_currentDecoded is null)
        {
            return;
        }

        var oldZoom = _zoom;
        var newZoom = ViewportCalculator.ZoomStepIn(oldZoom);
        var ratio = newZoom / Math.Max(0.0001, oldZoom);
        _zoom = newZoom;
        _panX *= ratio;
        _panY *= ratio;
        ApplyTransformAndLabel();
    }

    private void ZoomOut()
    {
        if (_currentDecoded is null)
        {
            return;
        }

        var oldZoom = _zoom;
        var newZoom = ViewportCalculator.ZoomStepOut(oldZoom);
        var ratio = newZoom / Math.Max(0.0001, oldZoom);
        _zoom = newZoom;
        _panX *= ratio;
        _panY *= ratio;
        ApplyTransformAndLabel();
    }

    private void SetZoomActualSize()
    {
        if (_currentDecoded is null)
        {
            return;
        }

        _zoom = 1.0;
        _panX = 0.0;
        _panY = 0.0;
        ApplyTransformAndLabel();
    }

    private void SetZoomFitWindow()
    {
        if (_currentDecoded is null)
        {
            return;
        }

        var (physW, physH) = GetEffectiveScreenPhysicalSize();
        _zoom = ViewportCalculator.ComputeFitZoom(
            _currentDecoded.PixelWidth,
            _currentDecoded.PixelHeight,
            physW,
            physH,
            _dpiScaleX,
            _dpiScaleY);
        _panX = 0.0;
        _panY = 0.0;
        ApplyTransformAndLabel();
    }

    private void ToggleActualOrFit()
    {
        if (_currentDecoded is null)
        {
            return;
        }

        if (Math.Abs(_zoom - 1.0) > 0.015)
        {
            SetZoomActualSize();
        }
        else
        {
            SetZoomFitWindow();
        }
    }

    private void NavigatePrevious()
    {
        if (!CanGoPrevious)
        {
            return;
        }

        LoadImageAtIndex(_currentIndex - 1);
    }

    private void NavigateNext()
    {
        if (!CanGoNext)
        {
            return;
        }

        LoadImageAtIndex(_currentIndex + 1);
    }

    private void UpdateNavUiState()
    {
        var canPrev = CanGoPrevious;
        var canNext = CanGoNext;

        _leftNavZone.Visibility = canPrev ? Visibility.Visible : Visibility.Collapsed;
        _leftNavZone.IsHitTestVisible = canPrev;
        if (!canPrev)
        {
            _leftNavPill.BeginAnimation(OpacityProperty, null);
            _leftNavPill.Opacity = 0.0;
        }

        _rightNavZone.Visibility = canNext ? Visibility.Visible : Visibility.Collapsed;
        _rightNavZone.IsHitTestVisible = canNext;
        if (!canNext)
        {
            _rightNavPill.BeginAnimation(OpacityProperty, null);
            _rightNavPill.Opacity = 0.0;
        }

        _prevButton.IsEnabled = canPrev;
        _prevButton.Opacity = canPrev ? 1.0 : 0.30;

        _nextButton.IsEnabled = canNext;
        _nextButton.Opacity = canNext ? 1.0 : 0.30;
    }

    private void DownloadCurrentImage()
    {
        if (_currentIndex < 0 || _currentIndex >= _gallery.Count)
        {
            return;
        }

        var item = _gallery.Items[_currentIndex];
        var rawBytes = item.GetRawBytes();
        if (rawBytes is null || rawBytes.Length == 0)
        {
            ShowToast("无法读取图片原始数据");
            return;
        }

        var ext = _currentDecoded?.DetectedExtension ?? ImageDecoder.DetectExtension(rawBytes);
        var defaultFileName = item.SuggestedFileName;
        if (!defaultFileName.EndsWith(ext, StringComparison.OrdinalIgnoreCase))
        {
            defaultFileName += ext;
        }

        var dlg = new Microsoft.Win32.SaveFileDialog
        {
            Title = "下载图片",
            FileName = defaultFileName,
            DefaultExt = ext,
            Filter = $"图片文件 (*{ext})|*{ext}|所有文件 (*.*)|*.*"
        };

        bool? result;
        _isShowingDialog = true;
        Topmost = false;
        try
        {
            result = dlg.ShowDialog(this);
        }
        finally
        {
            _isShowingDialog = false;
            if (!_isClosing)
            {
                Topmost = true;
                Activate();
                Focus();
            }
        }

        if (result == true && !string.IsNullOrWhiteSpace(dlg.FileName))
        {
            try
            {
                SaveImageBytesToFile(dlg.FileName, rawBytes);
                ShowToast($"已保存：{Path.GetFileName(dlg.FileName)}");
            }
            catch (Exception ex)
            {
                ShowToast($"保存失败：{ex.Message}");
            }
        }
    }

    private void ShowToast(string message)
    {
        _toastTimer.Stop();
        _toastText.Text = message;
        _toastPill.Visibility = Visibility.Visible;
        AnimateOpacity(_toastPill, 1.0, 120);
        _toastTimer.Start();
    }

    private void ClosePreview()
    {
        if (_isClosing)
        {
            return;
        }

        _isClosing = true;
        Close();
    }

    private (double PhysicalWidth, double PhysicalHeight) GetEffectiveScreenPhysicalSize()
    {
        if (ActualWidth > 0 && ActualHeight > 0)
        {
            return (ActualWidth * _dpiScaleX, ActualHeight * _dpiScaleY);
        }

        return (_targetBounds.Width, _targetBounds.Height);
    }

    private void UpdateRootClip()
    {
        if (!_isWindowed || ActualWidth <= 0 || ActualHeight <= 0)
        {
            _rootGrid.Clip = null;
            return;
        }

        var clip = new RectangleGeometry(new Rect(0, 0, ActualWidth, ActualHeight), 8, 8);
        clip.Freeze();
        _rootGrid.Clip = clip;
    }

    private (Grid Zone, Border Pill) BuildProximityNavZone(
        bool isLeft,
        double zoneWidth,
        double edgeInset,
        double topInset,
        double bottomInset)
    {
        var restingBg = CreateFrozenBrush(Color.FromArgb(0xCC, 0x1C, 0x1D, 0x21));
        var hoverBg = CreateFrozenBrush(Color.FromArgb(0xEE, 0x28, 0x2A, 0x30));
        var restingBorder = CreateFrozenBrush(Color.FromArgb(0x2E, 0xFF, 0xFF, 0xFF));
        var hoverBorder = CreateFrozenBrush(Color.FromArgb(0x52, 0xFF, 0xFF, 0xFF));

        var pill = new Border
        {
            Width = 48,
            Height = 48,
            CornerRadius = new CornerRadius(24),
            HorizontalAlignment = isLeft ? HorizontalAlignment.Left : HorizontalAlignment.Right,
            VerticalAlignment = VerticalAlignment.Center,
            Margin = isLeft ? new Thickness(edgeInset, 0, 0, 0) : new Thickness(0, 0, edgeInset, 0),
            Background = restingBg,
            BorderBrush = restingBorder,
            BorderThickness = new Thickness(1),
            Opacity = 0.0,
            Child = isLeft ? PreviewIcons.CreateChevronLeftIcon() : PreviewIcons.CreateChevronRightIcon()
        };

        var zone = new Grid
        {
            Width = zoneWidth,
            HorizontalAlignment = isLeft ? HorizontalAlignment.Left : HorizontalAlignment.Right,
            VerticalAlignment = VerticalAlignment.Stretch,
            Margin = new Thickness(0, topInset, 0, bottomInset),
            Background = Brushes.Transparent,
            Cursor = Cursors.Hand
        };
        zone.Children.Add(pill);

        zone.MouseEnter += (_, _) =>
        {
            pill.Background = hoverBg;
            pill.BorderBrush = hoverBorder;
            AnimateOpacity(pill, 1.0, 140);
        };
        zone.MouseLeave += (_, _) =>
        {
            pill.Background = restingBg;
            pill.BorderBrush = restingBorder;
            AnimateOpacity(pill, 0.0, 220);
        };
        zone.MouseLeftButtonDown += (_, e) =>
        {
            e.Handled = true;
            if (isLeft)
            {
                NavigatePrevious();
            }
            else
            {
                NavigateNext();
            }
        };
        zone.MouseLeftButtonUp += (_, e) => e.Handled = true;

        return (zone, pill);
    }

    private static Button BuildPercentageToolbarButton(TextBlock labelText)
    {
        var hoverBrush = CreateFrozenBrush(Color.FromArgb(0x28, 0xFF, 0xFF, 0xFF));
        var pressedBrush = CreateFrozenBrush(Color.FromArgb(0x46, 0xFF, 0xFF, 0xFF));

        var template = new ControlTemplate(typeof(Button));
        var borderFactory = new FrameworkElementFactory(typeof(Border), "chrome");
        borderFactory.SetValue(Border.HeightProperty, 34.0);
        borderFactory.SetValue(Border.MinWidthProperty, 54.0);
        borderFactory.SetValue(Border.PaddingProperty, new Thickness(10, 0, 10, 0));
        borderFactory.SetValue(Border.CornerRadiusProperty, new CornerRadius(17));
        borderFactory.SetValue(Border.BackgroundProperty, Brushes.Transparent);

        var presenterFactory = new FrameworkElementFactory(typeof(ContentPresenter));
        presenterFactory.SetValue(HorizontalAlignmentProperty, HorizontalAlignment.Center);
        presenterFactory.SetValue(VerticalAlignmentProperty, VerticalAlignment.Center);
        borderFactory.AppendChild(presenterFactory);
        template.VisualTree = borderFactory;

        var hoverTrigger = new Trigger { Property = UIElement.IsMouseOverProperty, Value = true };
        hoverTrigger.Setters.Add(new Setter(Border.BackgroundProperty, hoverBrush, "chrome"));
        template.Triggers.Add(hoverTrigger);

        var pressedTrigger = new Trigger { Property = System.Windows.Controls.Primitives.ButtonBase.IsPressedProperty, Value = true };
        pressedTrigger.Setters.Add(new Setter(Border.BackgroundProperty, pressedBrush, "chrome"));
        template.Triggers.Add(pressedTrigger);

        return new Button
        {
            Height = 34,
            MinWidth = 54,
            Margin = new Thickness(2, 0, 2, 0),
            Cursor = Cursors.Hand,
            ToolTip = "点击切换 100% 实际大小 / 适合窗口",
            Focusable = false,
            Content = labelText,
            Background = Brushes.Transparent,
            BorderThickness = new Thickness(0),
            Template = template
        };
    }

    private static Button BuildCircularButton(
        UIElement icon,
        double size,
        Color hoverColor,
        string tooltip,
        Color? restingColor = null,
        Color? restingBorderColor = null)
    {
        var baseBrush = restingColor.HasValue ? CreateFrozenBrush(restingColor.Value) : Brushes.Transparent;
        var borderBrush = restingBorderColor.HasValue ? CreateFrozenBrush(restingBorderColor.Value) : Brushes.Transparent;
        var hoverBrush = CreateFrozenBrush(hoverColor);
        var pressedBrush = CreateFrozenBrush(Color.FromArgb(
            (byte)Math.Min(255, hoverColor.A + 30),
            hoverColor.R,
            hoverColor.G,
            hoverColor.B));

        var button = new Button
        {
            Width = size,
            Height = size,
            Margin = new Thickness(3, 0, 3, 0),
            Cursor = Cursors.Hand,
            ToolTip = tooltip,
            Focusable = false,
            Content = icon,
            Background = baseBrush,
            BorderThickness = new Thickness(0),
            Template = BuildCircularButtonTemplate(size, baseBrush, borderBrush, hoverBrush, pressedBrush)
        };

        return button;
    }

    private static ControlTemplate BuildCircularButtonTemplate(
        double size,
        Brush baseBrush,
        Brush borderBrush,
        Brush hoverBrush,
        Brush pressedBrush)
    {
        var template = new ControlTemplate(typeof(Button));

        var borderFactory = new FrameworkElementFactory(typeof(Border), "chrome");
        borderFactory.SetValue(Border.WidthProperty, size);
        borderFactory.SetValue(Border.HeightProperty, size);
        borderFactory.SetValue(Border.CornerRadiusProperty, new CornerRadius(size / 2.0));
        borderFactory.SetValue(Border.BackgroundProperty, baseBrush);
        borderFactory.SetValue(Border.BorderBrushProperty, borderBrush);
        borderFactory.SetValue(Border.BorderThicknessProperty, new Thickness(1));

        var presenterFactory = new FrameworkElementFactory(typeof(ContentPresenter));
        presenterFactory.SetValue(HorizontalAlignmentProperty, HorizontalAlignment.Center);
        presenterFactory.SetValue(VerticalAlignmentProperty, VerticalAlignment.Center);
        borderFactory.AppendChild(presenterFactory);

        template.VisualTree = borderFactory;

        var hoverTrigger = new Trigger { Property = UIElement.IsMouseOverProperty, Value = true };
        hoverTrigger.Setters.Add(new Setter(Border.BackgroundProperty, hoverBrush, "chrome"));
        template.Triggers.Add(hoverTrigger);

        var pressedTrigger = new Trigger { Property = System.Windows.Controls.Primitives.ButtonBase.IsPressedProperty, Value = true };
        pressedTrigger.Setters.Add(new Setter(Border.BackgroundProperty, pressedBrush, "chrome"));
        template.Triggers.Add(pressedTrigger);

        return template;
    }

    private static UIElement BuildToolbarDivider() => new Border
    {
        Width = 1,
        Height = 18,
        Margin = new Thickness(6, 0, 6, 0),
        VerticalAlignment = VerticalAlignment.Center,
        Background = CreateFrozenBrush(Color.FromArgb(0x2B, 0xFF, 0xFF, 0xFF))
    };

    private static (System.Drawing.Rectangle Bounds, bool IsWindowed) ResolveTargetPlacement(
        PreviewMonitorMode mode,
        IntPtr excelHwnd)
    {
        if (mode == PreviewMonitorMode.ExcelWindow &&
            NativeMethods.TryGetVisibleWindowBounds(excelHwnd, out var excelBounds, out var isMaximized))
        {
            return (excelBounds, !isMaximized);
        }

        if (mode != PreviewMonitorMode.PrimaryScreen && excelHwnd != IntPtr.Zero)
        {
            try
            {
                return (Forms.Screen.FromHandle(excelHwnd).Bounds, false);
            }
            catch
            {
            }
        }

        return (Forms.Screen.PrimaryScreen?.Bounds ?? new System.Drawing.Rectangle(0, 0, 1920, 1080), false);
    }

    private static DrawingBrush CreateSubtleCheckerboardBrush()
    {
        var dark = CreateFrozenBrush(Color.FromRgb(0x23, 0x25, 0x2A));
        var light = CreateFrozenBrush(Color.FromRgb(0x2B, 0x2E, 0x34));

        var group = new DrawingGroup();
        group.Children.Add(new GeometryDrawing(dark, null, new RectangleGeometry(new Rect(0, 0, 16, 16))));
        group.Children.Add(new GeometryDrawing(light, null, new RectangleGeometry(new Rect(0, 0, 8, 8))));
        group.Children.Add(new GeometryDrawing(light, null, new RectangleGeometry(new Rect(8, 8, 8, 8))));

        var brush = new DrawingBrush(group)
        {
            TileMode = TileMode.Tile,
            Viewport = new Rect(0, 0, 16, 16),
            ViewportUnits = BrushMappingMode.Absolute
        };
        brush.Freeze();
        return brush;
    }

    private static void AnimateOpacity(UIElement element, double targetOpacity, int durationMs, bool collapseOnZero = false)
    {
        var anim = new DoubleAnimation
        {
            To = targetOpacity,
            Duration = TimeSpan.FromMilliseconds(durationMs),
            EasingFunction = new QuadraticEase { EasingMode = EasingMode.EaseOut }
        };

        if (collapseOnZero && targetOpacity <= 0.0)
        {
            anim.Completed += (_, _) =>
            {
                if (element.Opacity <= 0.01)
                {
                    element.Visibility = Visibility.Collapsed;
                }
            };
        }

        element.BeginAnimation(OpacityProperty, anim);
    }

    private static SolidColorBrush CreateFrozenBrush(Color color)
    {
        var brush = new SolidColorBrush(color);
        brush.Freeze();
        return brush;
    }
}
