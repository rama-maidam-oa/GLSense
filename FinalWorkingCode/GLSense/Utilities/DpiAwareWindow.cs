using System;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;

namespace GLSense.Utilities
{
    public class DpiAwareWindow : Window
    {
        [DllImport("user32.dll")]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y, int cx, int cy, uint uFlags);

        [DllImport("user32.dll")]
        private static extern bool RedrawWindow(IntPtr hWnd, IntPtr lprcUpdate, IntPtr hrgnUpdate, uint flags);

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern int ShowCursor(bool bShow);

        private const uint SWP_NOMOVE = 0x0002;
        private const uint SWP_NOSIZE = 0x0001;
        private const uint SWP_NOZORDER = 0x0004;
        private const uint SWP_NOACTIVATE = 0x0010;
        private const uint SWP_FRAMECHANGED = 0x0020;

        private const uint RDW_INVALIDATE = 0x0001;
        private const uint RDW_ERASE = 0x0004;
        private const uint RDW_FRAME = 0x0400;
        private const uint RDW_ALLCHILDREN = 0x0080;
        private const uint RDW_UPDATENOW = 0x0100;

        private HwndSource _hwndSource;
        private IntPtr _excelOwnerHwnd = IntPtr.Zero;
        private double _currentScaleFactor = 1.0;
        private readonly ScaleTransform _dpiScaleTransform = new ScaleTransform(1.0, 1.0);
        private readonly string _windowName;
        private bool _layoutRefreshPending;
        private bool _initialLayoutApplied;
        private double _initialMaxWidth = double.NaN;
        private double _initialMaxHeight = double.NaN;
        private double _initialMinHeight = double.NaN;

        public bool EnableAutoLayoutRefresh { get; set; } = true;
        public bool EnableExcelCentering { get; set; } = true;
        public bool EnableEscapeToClose { get; set; } = true;

        public double CurrentScaleFactor => _currentScaleFactor;
        public bool AutoClampToWorkArea { get; set; } = true;
        public double WorkAreaMargin { get; set; } = 24d;
        public double? MaxWidthCap { get; set; } = 1400d;
        public double? MaxHeightCap { get; set; } = null;

        /// <summary>
        /// When set to true, completely disables all auto-sizing and clamping logic.
        /// Use this for message boxes and dialogs that should respect user resizing.
        /// </summary>
        public bool DisableAutoSizing { get; set; } = false;

        public double MinContentScale { get; set; } = 0.85;

        public DpiAwareWindow()
        {
            try
            {
                _windowName = GetType().Name;
                LogUtility.LogDebug($"[{_windowName}] constructing window");

                AddHandler(UIElement.PreviewMouseDownEvent, new MouseButtonEventHandler(OnWindowPreviewMouseDown), true);
                AddHandler(UIElement.PreviewKeyDownEvent, new KeyEventHandler(OnWindowPreviewKeyDown), true);
                KeyDown += OnWindowKeyDown;
                AddHandler(UIElement.PreviewTextInputEvent, new TextCompositionEventHandler(OnWindowPreviewTextInput), true);

                // Ensures mouse wheel scrolling works on hover for every window derived
                // from this base class - see MouseWheelFocusHelper for the root cause
                // harmless no-op here since a shown top-level Window already has focus
                // the fix matters for content embedded via ElementHost/HWND-reparenting,
                // e.g. the Balance Configurator task pane).
                MouseWheelFocusHelper.EnableHoverToScroll(this);

                WpfAppManager.EnsureApplication();

                // A progress window built on its own UI thread (ProgressWindowHost) is set up right here: `this` belongs
                // to that thread, and marshalling to the main WPF thread would throw (and block on a busy Excel).
                Action<Action> run = Application.Current?.Dispatcher.CheckAccess() == false
                    ? (Action<Action>)(a => a())
                    : WpfAppManager.InvokeOnWpfThread;
                run(() =>
                {
                    try
                    {
                        using (DpiAwarenessHelper.SetPerMonitorAware())
                        {
                            this.UseLayoutRounding = true;
                            this.SnapsToDevicePixels = true;
                            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
                            RenderOptions.SetBitmapScalingMode(this, BitmapScalingMode.HighQuality);

                            this.SourceInitialized += OnSourceInitialized;
                            this.Loaded += OnLoaded;
                            this.ContentRendered += OnContentRenderedDebug;
                            this.Closed += OnClosedDebug;
                            this.Closed += RestoreOwnerFocusOnClosed;
                            this.Unloaded += OnUnloadedDebug;
                        }
                    }
                    catch (Exception ex)
                    {
                        LogUtility.LogException(ex, $"DpiAwareWindow constructor ({_windowName})");
                    }
                });
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow constructor (fatal)");
            }
        }

        protected override void OnInitialized(EventArgs e)
        {
            try
            {
                LogUtility.LogDebug($"[{_windowName}] initialized");
                base.OnInitialized(e);
            }
            catch (System.IO.IOException ex)
            {
                LogUtility.LogException(ex, $"DpiAwareWindow.OnInitialized ({_windowName})");
            }
        }

        public void SetExcelOwner(IntPtr excelHwnd)
        {
            try
            {
                var helper = new WindowInteropHelper(this);
                helper.Owner = excelHwnd;
                _excelOwnerHwnd = excelHwnd;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.SetExcelOwner");
            }
        }

        // OISR-23017: the native window is created inside ShowDialog()/Show(), not in the constructor, and by
        // then Office has usually switched this (Excel's main) thread back to its own DPI awareness - so the
        // window came out System-aware at Excel's start-up DPI. After a display-scale change with Excel open
        // (docking/undocking, changing Scale), Windows kept mapping mouse input for the old DPI while the
        // content was drawn at the new one: hover flickered and clicks missed. Creating the window (and, for
        // a modal window, every popup it opens while it is up) under Per-Monitor-V2 fixes that.
        public bool? ShowDialogWithOwner(IntPtr excelHwnd)
        {
            using (DpiAwarenessHelper.SetPerMonitorAware())
            {
                return ShowDialogWithOwnerCore(excelHwnd);
            }
        }

        private bool? ShowDialogWithOwnerCore(IntPtr excelHwnd)
        {
            try
            {
                SetExcelOwner(excelHwnd);
                return this.ShowDialog();
            }
            catch (System.IO.IOException ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.ShowDialogWithOwner (IO, retrying)");
                System.Threading.Thread.Sleep(100);
                SetExcelOwner(excelHwnd);
                return this.ShowDialog();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.ShowDialogWithOwner (retrying)");
                try
                {
                    return this.ShowDialog();
                }
                catch (Exception innerEx)
                {
                    LogUtility.LogException(innerEx, "DpiAwareWindow.ShowDialogWithOwner (critical, retry failed)");
                    return null;
                }
            }
        }

        public void ShowWithOwner(IntPtr excelHwnd)
        {
            using (DpiAwarenessHelper.SetPerMonitorAware()) // OISR-23017, see ShowDialogWithOwner
            {
                ShowWithOwnerCore(excelHwnd);
            }
        }

        private void ShowWithOwnerCore(IntPtr excelHwnd)
        {
            try
            {
                SetExcelOwner(excelHwnd);
                this.Show();
            }
            catch (System.IO.IOException ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.ShowWithOwner (IO, retrying)");
                System.Threading.Thread.Sleep(100);
                SetExcelOwner(excelHwnd);
                this.Show();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.ShowWithOwner (retrying)");
                try
                {
                    this.Show();
                }
                catch (Exception innerEx)
                {
                    LogUtility.LogException(innerEx, "DpiAwareWindow.ShowWithOwner (critical, retry failed)");
                }
            }
        }

        // Dismisses the shared WindowLoadingPlaceholder once this window's own first real
        // frame is ready (ContentRendered), or immediately if it closes before that ever
        // happens (e.g. an exception during load) - the placeholder's own 3-second safety
        // timer covers any path that hits neither. Hooked once per Show/ShowDialog call
        // rather than in the constructor, since the placeholder should only be up for the
        // span between "user asked to see this window" and "this window is actually ready."
        private void HookPlaceholderDismissal(int generation)
        {
            if (generation < 0)
                return;

            void Dismiss(object sender, EventArgs e)
            {
                this.ContentRendered -= Dismiss;
                this.Closed -= Dismiss;
                WindowLoadingPlaceholder.Hide(generation);
            }

            this.ContentRendered += Dismiss;
            this.Closed += Dismiss;
        }

        private void OnWindowPreviewMouseDown(object sender, MouseButtonEventArgs e)
        {
            DismissActiveToast();
        }

        private void OnWindowPreviewKeyDown(object sender, KeyEventArgs e)
        {
            DismissActiveToast();

            if (e.Key == Key.Escape && IsInteractionOverlayVisible())
            {
                e.Handled = true;
            }
        }

        // Escape closes the window on the bubbling KeyDown, and only if nothing inside used it: an open dropdown or a
        // DataGrid cell edit handles Escape itself, so it no longer closes the whole dialog (AIPowered CLAUDE.md 5).
        private void OnWindowKeyDown(object sender, KeyEventArgs e)
        {
            if (!e.Handled && EnableEscapeToClose && e.Key == Key.Escape)
            {
                e.Handled = true;
                Close();
            }
        }

        private void OnWindowPreviewTextInput(object sender, TextCompositionEventArgs e)
        {
            DismissActiveToast();
        }

        private void DismissActiveToast()
        {
            try
            {
                if (FindName("AppOverlayControl") is FrameworkElement overlay)
                {
                    var dismissMethod = overlay.GetType().GetMethod("DismissToast", Type.EmptyTypes);
                    dismissMethod?.Invoke(overlay, null);
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogDebug($"[{_windowName}] toast dismiss ignored: {ex.Message}");
            }
        }

        private bool IsInteractionOverlayVisible()
        {
            try
            {
                if (FindName("AppOverlayControl") is GLSense.Views.AppOverlay overlay)
                    return overlay.IsBusyVisible || overlay.IsConfirmVisible;
            }
            catch (Exception ex)
            {
                LogUtility.LogDebug($"[{_windowName}] overlay interaction check ignored: {ex.Message}");
            }

            return false;
        }

        private void OnSourceInitialized(object sender, EventArgs e)
        {
            try
            {
                LogUtility.LogDebug($"[{_windowName}] source initialized");
                _hwndSource = PresentationSource.FromVisual(this) as HwndSource;
                _hwndSource?.AddHook(WndProc);
                if (_hwndSource != null)
                    DpiAwarenessHelper.LogIfDpiChanged(DpiAwarenessHelper.GetMonitorDpi(_hwndSource.Handle), $"{_windowName} (opening)");

                // Run the DPI/fit/center pass now, synchronously, while the window still
                // has no on-screen presence at all (SourceInitialized fires once the HWND
                // exists but strictly before Show()/ShowDialog() calls ShowWindow) - not
                // later via OnLoaded's deferred Dispatcher callback, which used to run
                // after the window was already visible at its placeholder
                // WindowStartupLocation="CenterOwner" position/size (computed before
                // layout resolved the window's real content size), producing a visible
                // resize/reposition "pop" right on top of the window's first frame. Doing
                // the exact same math here instead means Show() paints the correct final
                // size/position on the very first frame - there is nothing left to
                // visibly correct afterward. This does NOT touch Opacity/Visibility/
                // Position of an already-visible window - it only sets these properties
                // before the window has ever been shown, which is the same thing any WPF
                // app does when it sizes/positions a window up front.
                //
                // OnLoaded no longer re-runs this after the window is shown (removed - see
                // its own comment for why a second pass there wasn't actually safe).
                if (!DisableAutoSizing)
                {
                    CaptureInitialWindowConstraints();
                    ApplyLayoutRefresh();
                }

                // Show the shared loading placeholder sized/positioned to match this
                // window's own resolved geometry - not a generic small box - so the
                // transition feels like "the window was already there, its content just
                // finished loading" instead of a small unrelated indicator jumping to a
                // differently-sized/positioned real window. Done here (after
                // ApplyLayoutRefresh) rather than in ShowDialogWithOwner/ShowWithOwner,
                // since Left/Top/Width/Height are only final once that pass has run.
                // Falls back to a small generic box near Excel (inside
                // WindowLoadingPlaceholder itself) if this window's size isn't resolved
                // yet, e.g. DisableAutoSizing dialogs.
                // The shared placeholder lives on the main WPF thread; a window on its own UI thread (progress
                // window, ProgressWindowHost) paints by itself and must not touch it (AIPowered CLAUDE.md 112).
                if (Application.Current?.Dispatcher.CheckAccess() == true)
                {
                    int placeholderGen = WindowLoadingPlaceholder.ShowMatching(
                        Left, Top, ResolveExpectedWidth(), ResolveExpectedHeight(), _excelOwnerHwnd);
                    HookPlaceholderDismissal(placeholderGen);
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, $"DpiAwareWindow.OnSourceInitialized ({_windowName})");
            }
        }

        // Clamps the resolved Width/Height against this window's own Min/Max constraints,
        // since FitToAvailableWorkArea's Width/Height assignment (based on measuring
        // Content before any async data has loaded) can land under MinWidth/MinHeight at
        // this early point even though WPF will enforce those floors on the real,
        // eventually-visible window regardless. Returns NaN if Width/Height aren't usable
        // (e.g. DisableAutoSizing windows that never ran FitToAvailableWorkArea) so the
        // placeholder can fall back to its own generic sizing instead of a bogus target.
        private double ResolveExpectedWidth()
        {
            if (double.IsNaN(Width) || double.IsInfinity(Width))
                return double.NaN;

            double w = Width;
            if (!double.IsNaN(MinWidth)) w = Math.Max(w, MinWidth);
            if (!double.IsPositiveInfinity(MaxWidth)) w = Math.Min(w, MaxWidth);
            return w;
        }

        private double ResolveExpectedHeight()
        {
            if (double.IsNaN(Height) || double.IsInfinity(Height))
                return double.NaN;

            double h = Height;
            if (!double.IsNaN(MinHeight)) h = Math.Max(h, MinHeight);
            if (!double.IsPositiveInfinity(MaxHeight)) h = Math.Min(h, MaxHeight);
            return h;
        }

        private void OnLoaded(object sender, RoutedEventArgs e)
        {
            try
            {
                LogUtility.LogDebug($"[{_windowName}] loaded - applying DPI adjustments");

                // Used to queue a second ApplyLayoutRefresh() here via
                // Dispatcher.BeginInvoke(..., DispatcherPriority.Loaded) as a "harmless
                // idempotent safety re-check" - but that callback runs *after* Show() has
                // already made the window visible, and isn't actually idempotent if real
                // content (a WebView2 control, a DataGrid) settles its size between
                // SourceInitialized and Loaded: FitToAvailableWorkArea can compute a
                // different target and visibly resize/reposition the already-shown
                // window - reported as the window "dancing"/repositioning to center right
                // before its busy overlay appears. OnSourceInitialized's synchronous pass
                // already does this correctly before the window is ever shown, so this
                // second pass is removed rather than gated - it was never confirmed
                // necessary in the first place.

                LogUtility.LogDebug($"[{_windowName}] load complete");
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, $"DpiAwareWindow.OnLoaded ({_windowName})");
            }
        }

        private void QueueLayoutRefresh(System.Windows.Threading.DispatcherPriority priority)
        {
            if (_layoutRefreshPending)
                return;

            _layoutRefreshPending = true;
            Dispatcher.BeginInvoke(new Action(() =>
            {
                _layoutRefreshPending = false;
                ApplyLayoutRefresh();
            }), priority);
        }

        private void ApplyLayoutRefresh()
        {
            try
            {
                if (!EnableAutoLayoutRefresh || DisableAutoSizing)
                    return;

                AdjustForCurrentDpi();
                FitToAvailableWorkArea();

                if (EnableExcelCentering && !_initialLayoutApplied)
                {
                    _initialLayoutApplied = true;
                    CenterOverOwnerOnce();
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.ApplyLayoutRefresh");
            }
        }

        public void RefreshWindowLayout()
        {
            try
            {
                if (DisableAutoSizing)
                    return;

                if (!Dispatcher.CheckAccess())
                {
                    QueueLayoutRefresh(System.Windows.Threading.DispatcherPriority.Background);
                    return;
                }

                if (Content is FrameworkElement root)
                {
                    root.InvalidateMeasure();
                    root.InvalidateArrange();
                }

                QueueLayoutRefresh(System.Windows.Threading.DispatcherPriority.Render);
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.RefreshWindowLayout");
            }
        }

        private IntPtr WndProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled)
        {
            try
            {
                const int WM_DPICHANGED = 0x02E0;

                // OISR-23017: WPF itself now scales Per-Monitor-V2 windows (AddinModule turns on
                // Switch.System.Windows.DoNotScaleForDpiChanges=false), so leave WM_DPICHANGED unhandled:
                // WPF re-renders at the new DPI and moves/resizes the window to Windows' suggested rect.
                // The old handling here (a LayoutTransform of newDpi/96 + resize, handled=true) assumed WPF
                // never rescaled and would now double-scale. Afterwards only re-clamp to the work area.
                if (msg == WM_DPICHANGED)
                    DpiAwarenessHelper.LogIfDpiChanged((uint)(wParam.ToInt64() & 0xFFFF), _windowName);

                if (msg == WM_DPICHANGED && !DisableAutoSizing)
                {
                    Dispatcher.BeginInvoke(new Action(() =>
                    {
                        try
                        {
                            _currentScaleFactor = GetCurrentScaleFactor();
                            EnsureFitsWorkArea();
                        }
                        catch (Exception ex)
                        {
                            LogUtility.LogException(ex, "DpiAwareWindow.WndProc (after DPI change)");
                        }
                    }), System.Windows.Threading.DispatcherPriority.Background);
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.WndProc");
            }

            return IntPtr.Zero;
        }

        private void AdjustForCurrentDpi()
        {
            try
            {
                _currentScaleFactor = GetCurrentScaleFactor();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.AdjustForCurrentDpi");
            }
        }

        private void ApplyScaleTransform(double scaleFactor)
        {
            if (Content is not FrameworkElement element)
            {
                return;
            }

            if (Math.Abs(scaleFactor - 1.0) < 0.001)
            {
                element.LayoutTransform = Transform.Identity;
                return;
            }

            if (Math.Abs(scaleFactor - _currentScaleFactor) < 0.001)
            {
                return;
            }

            try
            {
                _dpiScaleTransform.ScaleX = scaleFactor;
                _dpiScaleTransform.ScaleY = scaleFactor;
                element.LayoutTransform = _dpiScaleTransform;
                element.InvalidateMeasure();
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.ApplyScaleTransform");
            }
        }

        private void FitToAvailableWorkArea()
        {
            if (!AutoClampToWorkArea || DisableAutoSizing)
                return;

            try
            {
                if (Content is not FrameworkElement root)
                {
                    return;
                }

                var workArea = GetWorkAreaDip(); // OISR-23017: per-monitor, see GetWorkAreaDip
                var availableWidth = Math.Max(0, workArea.Width - (WorkAreaMargin * 2));
                var availableHeight = Math.Max(0, workArea.Height - (WorkAreaMargin * 2));

                var requestedMaxWidth = GetEffectiveRequestedMaxWidth();
                if (!double.IsPositiveInfinity(requestedMaxWidth))
                    availableWidth = Math.Min(availableWidth, requestedMaxWidth);

                if (MaxWidthCap.HasValue)
                    availableWidth = Math.Min(availableWidth, MaxWidthCap.Value);

                if (MaxHeightCap.HasValue)
                    availableHeight = Math.Min(availableHeight, MaxHeightCap.Value);

                root.Measure(new Size(double.PositiveInfinity, double.PositiveInfinity));
                var desiredWidth = root.DesiredSize.Width;
                var desiredHeight = root.DesiredSize.Height;

                // If an initial MinHeight was specified on the window, treat it as
                // a logical minimum content height when calculating fit and scale.
                // This prevents the window from being rendered too-small when no
                // explicit content requires space, while still allowing the
                // clamping logic below to reduce the window if the work area is
                // smaller (so it will not prevent clamping to the taskbar).
                if (!double.IsNaN(_initialMinHeight) && _initialMinHeight > 0)
                {
                    desiredHeight = Math.Max(desiredHeight, _initialMinHeight);
                }

                if (desiredWidth <= 0 || desiredHeight <= 0)
                    return;

                var rawScale = Math.Min(availableWidth / desiredWidth, availableHeight / desiredHeight);
                var fitScale = Math.Min(1.0, rawScale);

                if (MinContentScale > 0 && fitScale < MinContentScale)
                {
                    fitScale = MinContentScale;
                }

                ApplyScaleTransform(fitScale);

                var targetWidth = Math.Min(desiredWidth * fitScale, availableWidth);
                var targetHeight = Math.Min(desiredHeight * fitScale, availableHeight);

                // Capture the size/position as they stood before this method changes them,
                // so we can recenter around the same center point afterward (see
                // RecenterAfterSizeChange for why this matters - WindowStartupLocation only
                // centers the window once, and any resize after that anchors at the current
                // Left/Top, silently drifting the window off-center as it grows/shrinks).
                double previousLeft = Left;
                double previousTop = Top;
                double previousWidth = Width;
                double previousHeight = Height;
                bool sizeChanged = false;

                // NaN-safe: Math.Abs(x - NaN) is NaN, and NaN > 0.5 is always false, so a
                // window that never had an explicit Width/Height set in XAML (only
                // MinWidth/MaxWidth, e.g. GLLOVs/GLCubeDetails) had this comparison
                // silently never trigger on its very first layout pass - Width/Height
                // stayed NaN forever, and this window rendered at bare MinWidth/MinHeight
                // via WPF's own fallback sizing instead of this method's actual
                // content-fit target. Treat "was never set" as "changed."
                if (targetWidth > 0 && (double.IsNaN(previousWidth) || Math.Abs(targetWidth - previousWidth) > 0.5))
                {
                    Width = targetWidth;
                    sizeChanged = true;
                }

                if (targetHeight > 0 && (double.IsNaN(previousHeight) || Math.Abs(targetHeight - previousHeight) > 0.5))
                {
                    Height = targetHeight;
                    sizeChanged = true;
                }

                MaxWidth = availableWidth;
                MaxHeight = availableHeight;

                if (sizeChanged)
                {
                    RecenterAfterSizeChange(previousLeft, previousTop, previousWidth, previousHeight);
                    ForceFrameRedraw();
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.FitToAvailableWorkArea");
            }
        }

        // WindowStyle="None" windows still get a DWM-drawn drop shadow around their real
        // client area, and resizing programmatically (Width/Height set from code, not a
        // user drag) can leave stale rendering behind at the old edge - confirmed via a
        // screenshot on GLLOVs (whose grid growing from empty to 20+ rows after async
        // load triggers a real resize here) showing a large solid-black rectangle, too
        // big to be just a shadow line - a torn/stale backbuffer region, not erased when
        // the window narrowed. SWP_FRAMECHANGED alone only recomputes the non-client
        // frame/shadow, not the client area, so it wasn't enough on its own.
        // RedrawWindow with INVALIDATE|ERASE|FRAME|ALLCHILDREN|UPDATENOW forces an
        // immediate full erase-and-repaint of the whole window regardless of the exact
        // cause. NOMOVE/NOSIZE/NOZORDER/NOACTIVATE on the SetWindowPos call mean neither
        // call itself moves/resizes/activates anything - Width/Height/Left/Top are
        // already set separately. Harmless to call before the window is shown
        // (SourceInitialized time) - there's nothing to redraw yet.
        private void ForceFrameRedraw()
        {
            try
            {
                var hwnd = _hwndSource?.Handle ?? IntPtr.Zero;
                if (hwnd == IntPtr.Zero)
                    return;

                SetWindowPos(hwnd, IntPtr.Zero, 0, 0, 0, 0,
                    SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
                RedrawWindow(hwnd, IntPtr.Zero, IntPtr.Zero,
                    RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_ALLCHILDREN | RDW_UPDATENOW);
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.ForceFrameRedraw");
            }
        }

        /// <summary>
        /// Recenters the window around the same center point it had before Width/Height
        /// were just changed by FitToAvailableWorkArea/EnsureFitsWorkArea, instead of
        /// leaving Left/Top untouched. A resize always grows/shrinks anchored at the
        /// window's current top-left corner, so without this, any post-centering resize
        /// (e.g. content growing once async data finishes loading, or the safety clamp in
        /// EnsureFitsWorkArea kicking in) silently drifts the window's true center away
        /// from wherever WindowStartupLocation originally centered it (typically
        /// CenterOwner against the Excel window) - this was the root cause of windows
        /// appearing off-center in the shipped MSI. Only called when this class itself
        /// changed Width/Height; never touches Left/Top for a plain user-initiated
        /// drag-resize (ResizeMode="CanResize"), since that doesn't go through either of
        /// those two methods unless the drag actually violates Min/MaxWidth/Height, in
        /// which case re-centering after the forced clamp is the correct behavior anyway.
        /// </summary>
        private void RecenterAfterSizeChange(double previousLeft, double previousTop, double previousWidth, double previousHeight)
        {
            try
            {
                if (double.IsNaN(previousLeft) || double.IsNaN(previousTop) ||
                    double.IsNaN(previousWidth) || double.IsNaN(previousHeight) ||
                    previousWidth <= 0 || previousHeight <= 0)
                {
                    return;
                }

                double centerX = previousLeft + (previousWidth / 2.0);
                double centerY = previousTop + (previousHeight / 2.0);

                PositionAroundCenter(centerX, centerY);
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.RecenterAfterSizeChange");
            }
        }

        /// <summary>
        /// Positions the window so its own center lands on (centerX, centerY) - i.e.
        /// Left/Top = center minus half of this window's own Width/Height - clamped so it
        /// can't be pushed off the visible work area. Shared by RecenterAfterSizeChange
        /// (recentering around the window's own previous center after a resize) and
        /// CenterOverOwnerOnce (centering around the owner/work-area's center on first
        /// layout). Centering must always subtract half of *this* window's size from the
        /// target center point - using the center point directly as Left/Top (as
        /// WindowStartupLocation effectively did here, since it ran before SizeToContent=
        /// "Manual" plus MinWidth/MinHeight had resolved this window's real size) leaves
        /// the window's left/top edge sitting at the center instead of the window's own
        /// center landing there.
        /// </summary>
        private void PositionAroundCenter(double centerX, double centerY)
        {
            // Width/Height (the DP) stays NaN for a SizeToContent="WidthAndHeight" window
            // (e.g. GLMessageWindow) until WPF resolves it from content during a real
            // layout pass - explicitly assigning Width from FitToAvailableWorkArea doesn't
            // stick for these, since SizeToContent governs that dimension instead.
            // ActualWidth/ActualHeight hold the true resolved size regardless of which
            // sizing mode is in play, so prefer those and only fall back to Width/Height.
            double effectiveWidth = ActualWidth > 0 ? ActualWidth : Width;
            double effectiveHeight = ActualHeight > 0 ? ActualHeight : Height;

            if (double.IsNaN(effectiveWidth) || double.IsNaN(effectiveHeight) || effectiveWidth <= 0 || effectiveHeight <= 0)
                return;

            double newLeft = centerX - (effectiveWidth / 2.0);
            double newTop = centerY - (effectiveHeight / 2.0);

            var workArea = GetWorkAreaDip(); // OISR-23017: per-monitor, see GetWorkAreaDip
            if (effectiveWidth < workArea.Width)
                newLeft = Math.Max(workArea.Left, Math.Min(newLeft, workArea.Right - effectiveWidth));
            if (effectiveHeight < workArea.Height)
                newTop = Math.Max(workArea.Top, Math.Min(newTop, workArea.Bottom - effectiveHeight));

            Left = newLeft;
            Top = newTop;
        }

        /// <summary>
        /// Explicitly centers the window over its owner (or the work area, if there is no
        /// owner) using this window's real, post-layout Width/Height - called exactly once,
        /// right after the first FitToAvailableWorkArea pass has resolved the window's true
        /// size. This is the fix for windows appearing off-center: WindowStartupLocation=
        /// "CenterOwner" (set in XAML) already ran once by this point, but for a window
        /// using SizeToContent="Manual" with only MinWidth/MinHeight/MaxWidth constraints
        /// (no explicit Width/Height), WPF performs that positioning before layout has
        /// resolved the window's real MinWidth/MinHeight-driven size - so it centers using
        /// a placeholder width, leaving the window's left edge sitting near the owner's
        /// center instead of the window's own center landing there. Re-centering here with
        /// the now-final Width/Height corrects that, independent of whatever
        /// WindowStartupLocation computed beforehand.
        /// </summary>
        private void CenterOverOwnerOnce()
        {
            try
            {
                // Forces a synchronous layout pass so ActualWidth/ActualHeight are
                // resolved from content before this window has ever been shown - valid
                // to call here since _hwndSource already exists (SourceInitialized has
                // already run), giving the visual tree a real PresentationSource to lay
                // out against. Without this, a SizeToContent="WidthAndHeight" window's
                // ActualWidth could still be 0 at this point, and PositionAroundCenter
                // would have nothing to center with.
                UpdateLayout();

                double centerX;
                double centerY;

                IntPtr ownerHwnd = new WindowInteropHelper(this).Owner;
                Rect ownerRectPx = default;
                bool haveOwnerRect = false;
                // OISR-22877: a minimized Excel window reports about (-32000,-32000), which the
                // work-area clamp turns into the top-left corner - center on the screen instead.
                if (ownerHwnd != IntPtr.Zero && !IsIconic(ownerHwnd))
                {
                    // OISR-23017: physical pixels regardless of the thread's current DPI context
                    using (DpiAwarenessHelper.SetPerMonitorAware())
                    {
                        haveOwnerRect = GetWindowRect(ownerHwnd, out ownerRectPx);
                    }
                }
                if (haveOwnerRect && ownerRectPx.Width > 0 && ownerRectPx.Height > 0 &&
                    ownerRectPx.Left > -30000 && ownerRectPx.Top > -30000)
                {
                    double scale = GetCurrentScaleFactor();
                    double ownerLeft = ownerRectPx.Left / scale;
                    double ownerTop = ownerRectPx.Top / scale;
                    double ownerWidth = ownerRectPx.Width / scale;
                    double ownerHeight = ownerRectPx.Height / scale;

                    centerX = ownerLeft + (ownerWidth / 2.0);
                    centerY = ownerTop + (ownerHeight / 2.0);
                }
                else
                {
                    var workArea = GetWorkAreaDip(); // OISR-23017: per-monitor, see GetWorkAreaDip
                    centerX = workArea.Left + (workArea.Width / 2.0);
                    centerY = workArea.Top + (workArea.Height / 2.0);
                }

                PositionAroundCenter(centerX, centerY);
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.CenterOverOwnerOnce");
            }
        }

        private double GetCurrentScaleFactor()
        {
            try
            {
                if (_hwndSource?.CompositionTarget != null)
                {
                    var scale = _hwndSource.CompositionTarget.TransformToDevice.M11;
                    if (scale > 0)
                        return scale;
                }
            }
            catch
            {
                // fall through to fallback logic
            }

            try
            {
                var dpi = DpiAwarenessHelper.GetWindowDpi(this);
                if (dpi > 0)
                    return dpi / 96.0;
            }
            catch
            {
                // ignore and fall back to 1.0
            }

            return 1.0;
        }

        // OISR-23017: the work area of the monitor this window (or its Excel owner) is on, in this
        // window's own DIPs. SystemParameters.WorkArea is in the process's start-up (system) DPI, which
        // after a display-scale change with Excel open no longer matches a Per-Monitor-V2 window's DPI,
        // so windows were sized/clamped/centered against the wrong area (e.g. pushed to the top).
        private System.Windows.Rect GetWorkAreaDip()
        {
            try
            {
                IntPtr hwnd = _hwndSource?.Handle ?? IntPtr.Zero;
                if (hwnd == IntPtr.Zero)
                    hwnd = _excelOwnerHwnd;
                if (hwnd != IntPtr.Zero)
                {
                    using (DpiAwarenessHelper.SetPerMonitorAware()) // physical pixels from GetMonitorInfo
                    {
                        IntPtr monitor = MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST);
                        var info = new MonitorInfo { cbSize = Marshal.SizeOf(typeof(MonitorInfo)) };
                        if (monitor != IntPtr.Zero && GetMonitorInfo(monitor, ref info) && info.rcWork.Width > 0)
                        {
                            double scale = GetCurrentScaleFactor();
                            return new System.Windows.Rect(info.rcWork.Left / scale, info.rcWork.Top / scale,
                                info.rcWork.Width / scale, info.rcWork.Height / scale);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.GetWorkAreaDip");
            }

            return SystemParameters.WorkArea;
        }

        private const uint MONITOR_DEFAULTTONEAREST = 0x00000002;

        [DllImport("user32.dll")]
        private static extern IntPtr MonitorFromWindow(IntPtr hwnd, uint dwFlags);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetMonitorInfo(IntPtr hMonitor, ref MonitorInfo lpmi);

        [StructLayout(LayoutKind.Sequential)]
        private struct MonitorInfo
        {
            public int cbSize;
            public Rect rcMonitor;
            public Rect rcWork;
            public uint dwFlags;
        }

        protected double DipToPixels(double dip)
        {
            return dip * _currentScaleFactor;
        }

        protected double PixelsToDip(double pixels)
        {
            return pixels / _currentScaleFactor;
        }

        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetWindowRect(IntPtr hWnd, out Rect lpRect);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsIconic(IntPtr hWnd);

        [StructLayout(LayoutKind.Sequential)]
        private struct Rect
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;
            public readonly int Width => Right - Left;
            public readonly int Height => Bottom - Top;
        }

        private System.Windows.Threading.DispatcherTimer _resizeSettleTimer;

        protected override void OnRenderSizeChanged(SizeChangedInfo sizeInfo)
        {
            base.OnRenderSizeChanged(sizeInfo);

            // Skip clamping if auto-sizing is disabled
            if (DisableAutoSizing || !AutoClampToWorkArea)
                return;

            // Content (e.g. a DataGrid) can grow across several back-to-back
            // RenderSizeChanged events as rows populate - reacting to every single one
            // made an already-visible window visibly resize/reposition more than once in
            // quick succession ("dancing"). Debounce into one settled call instead of
            // reacting immediately - restarts on every event, so EnsureFitsWorkArea only
            // actually runs once rendering has been quiet for 120ms.
            _resizeSettleTimer?.Stop();
            _resizeSettleTimer = new System.Windows.Threading.DispatcherTimer
            {
                Interval = TimeSpan.FromMilliseconds(120)
            };
            _resizeSettleTimer.Tick += (s, e) =>
            {
                _resizeSettleTimer.Stop();
                try
                {
                    EnsureFitsWorkArea();
                }
                catch (Exception ex)
                {
                    LogUtility.LogException(ex, "DpiAwareWindow.OnRenderSizeChanged (debounced clamp)");
                }
            };
            _resizeSettleTimer.Start();
        }

        protected void EnsureFitsWorkArea(double? marginOverride = null)
        {
            // Skip if auto-sizing is disabled
            if (DisableAutoSizing)
                return;

            var margin = marginOverride ?? WorkAreaMargin;
            try
            {
                double previousLeft = Left;
                double previousTop = Top;
                double previousWidth = Width;
                double previousHeight = Height;
                bool sizeChanged = false;

                var workArea = GetWorkAreaDip(); // OISR-23017: per-monitor, see GetWorkAreaDip

                var baseMaxWidth = Math.Max(0, workArea.Width - margin);
                var baseMaxHeight = Math.Max(0, workArea.Height - margin);

                var requestedMaxWidth = GetEffectiveRequestedMaxWidth();

                if (!double.IsPositiveInfinity(requestedMaxWidth))
                {
                    baseMaxWidth = Math.Min(baseMaxWidth, requestedMaxWidth);
                }

                if (MaxWidthCap.HasValue)
                {
                    baseMaxWidth = Math.Min(baseMaxWidth, MaxWidthCap.Value);
                }

                if (MaxHeightCap.HasValue)
                {
                    baseMaxHeight = Math.Min(baseMaxHeight, MaxHeightCap.Value);
                }

                var effectiveMaxWidth = double.IsPositiveInfinity(MaxWidth)
                    ? baseMaxWidth
                    : Math.Min(MaxWidth, baseMaxWidth);

                var effectiveMaxHeight = double.IsPositiveInfinity(MaxHeight)
                    ? baseMaxHeight
                    : Math.Min(MaxHeight, baseMaxHeight);

                MaxWidth = effectiveMaxWidth;
                MaxHeight = effectiveMaxHeight;

                if (MinWidth > effectiveMaxWidth)
                {
                    MinWidth = effectiveMaxWidth;
                }

                if (MinHeight > effectiveMaxHeight)
                {
                    MinHeight = effectiveMaxHeight;
                }

                if (Width > effectiveMaxWidth)
                {
                    Width = effectiveMaxWidth;
                    sizeChanged = true;
                }
                else if (Width < MinWidth)
                {
                    Width = MinWidth;
                    sizeChanged = true;
                }

                if (Height > effectiveMaxHeight)
                {
                    Height = effectiveMaxHeight;
                    sizeChanged = true;
                }
                else if (Height < MinHeight)
                {
                    Height = MinHeight;
                    sizeChanged = true;
                }

                // Only recenter when this method itself just forced a clamp - a plain
                // user drag-resize (ResizeMode="CanResize") stays within Min/MaxWidth/Height
                // and never reaches here, so ordinary manual resizing is left untouched.
                if (sizeChanged)
                {
                    RecenterAfterSizeChange(previousLeft, previousTop, previousWidth, previousHeight);
                    ForceFrameRedraw();
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "DpiAwareWindow.EnsureFitsWorkArea");
            }
        }

        private void OnContentRenderedDebug(object sender, EventArgs e)
        {
            try
            {
                LogUtility.LogDebug($"[{_windowName}] content rendered");
            }
            catch
            {
                // swallow
            }
        }

        private void OnClosedDebug(object sender, EventArgs e)
        {
            try
            {
                LogUtility.LogDebug($"[{_windowName}] closed");
            }
            catch
            {
                // swallow
            }
        }

        // Show() (non-modal), unlike ShowDialog(), does not automatically reactivate
        // the owner when a window closes - the OS just falls through to whatever
        // window is next in its own activation history, which can be a completely
        // unrelated application (confirmed via a live test with WebView2PopupWindow:
        // focus landed on a background terminal window, not Excel). Centralized here
        // so every DpiAwareWindow-derived window (dialogs, popups, message/wait
        // windows) gets this for free on any close - normal, programmatic, or forced -
        // rather than each window needing its own copy of this fix.
        private void RestoreOwnerFocusOnClosed(object sender, EventArgs e)
        {
            try
            {
                // A WebView2-hosted window (GLLogin / WebView2PopupWindow /
                // GLDrilldownCustomization) can still have its Chromium renderer holding
                // Win32 mouse capture at the exact moment this window closes (e.g. a
                // hover/drag state over the login page or an SSO popup right as it tears
                // down) - nothing here ever released that, the same gap that used to leave
                // keyboard focus stranded before Owner.Activate()/SetForegroundWindow below
                // were added. Left stuck, mouse messages keep routing to this now-destroyed
                // window's capture instead of whatever is really under the pointer, which
                // matches customer reports of the mouse pointer becoming invisible over
                // Excel right after GLSense login (same mechanism identified in the older
                // GLSense 10.5.1 VB.NET build's FormLogin.vb). ReleaseCapture() is a no-op
                // when nothing has capture, so this is safe to call unconditionally on every
                // window close, not just the three that host WebView2.
                ReleaseCapture();

                // Separate from mouse capture above: Windows' "Hide pointer while
                // typing" feature hides the cursor via its own visibility counter
                // (ShowCursor), unrelated to input routing. A known, Microsoft-
                // acknowledged WebView2 Runtime regression (152.0.4191.x+, see
                // https://github.com/MicrosoftEdge/WebView2Feedback/issues/5687)
                // never restores that counter when a WebView2 control/window
                // disappears while the cursor is in the hidden state, particularly
                // when more than one WebView2 control is active in the process
                // (true here - GLLogin's webView plus WebView2PopupWindow /
                // GLDrilldownCustomization's own instances). ShowCursor(true)
                // increments the counter; looping guards against it having been
                // decremented more than once, bounded so an already-visible cursor
                // doesn't spin.
                int cursorShowCount = ShowCursor(true);
                int cursorShowGuard = 0;
                while (cursorShowCount < 0 && cursorShowGuard < 25)
                {
                    cursorShowCount = ShowCursor(true);
                    cursorShowGuard++;
                }

                if (Owner != null)
                {
                    // Owned by another WPF window (e.g. a popup owned by GLLogin) -
                    // reactivating it is enough; that window's own native ownership
                    // chain (set via SetExcelOwner) takes care of Excel in turn.
                    Owner.Activate();
                }
                else if (_excelOwnerHwnd != IntPtr.Zero)
                {
                    // Owned directly by Excel's native HWND (SetExcelOwner /
                    // ShowWithOwner / ShowDialogWithOwner) - Window.Owner is never set
                    // for this path since Excel isn't a WPF Window, so force Excel's
                    // own window back to the foreground explicitly.
                    SetForegroundWindow(_excelOwnerHwnd);
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, $"DpiAwareWindow.RestoreOwnerFocusOnClosed ({_windowName})");
            }
        }

        private void OnUnloadedDebug(object sender, RoutedEventArgs e)
        {
            try
            {
                LogUtility.LogDebug($"[{_windowName}] unloaded");
            }
            catch
            {
                // swallow
            }
        }

        private void CaptureInitialWindowConstraints()
        {
            if (double.IsNaN(_initialMaxWidth))
            {
                _initialMaxWidth = MaxWidth;
            }

            if (double.IsNaN(_initialMaxHeight))
            {
                _initialMaxHeight = MaxHeight;
            }

            if (double.IsNaN(_initialMinHeight))
            {
                _initialMinHeight = MinHeight;
            }
        }

        private double GetEffectiveRequestedMaxWidth()
        {
            var maxWidth = double.IsNaN(_initialMaxWidth) ? MaxWidth : _initialMaxWidth;

            if (double.IsPositiveInfinity(maxWidth))
                return double.PositiveInfinity;

            return maxWidth + 200;
        }
    }
}
