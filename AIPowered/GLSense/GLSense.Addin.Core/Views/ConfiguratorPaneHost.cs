// ConfiguratorPaneHost.cs in GLSense.Addin.Core
//
// Group H (Balance Configurator pane) - HWND-reparenting bridge between the host's
// GLConfiguratorPane (a WinForms AddinExpress.XL.ADXExcelTaskPane - host-only, can't be
// referenced from this project) and this project's WPF content.
//
// Why this exists: the old monolith's GLConfiguratorPane directly did
// `_wpfControl = new GLBalanceConfigurator(this); _host = new ElementHost { Child =
// _wpfControl }; this.Controls.Add(_host);` - trivial, because everything ran in one
// AppDomain. In this architecture GLBalanceConfigurator (and its ~3000-line
// GLConfiguratorViewModel) live in Addin.Core's separate, hot-reloadable AppDomain, and a
// WPF FrameworkElement is not MarshalByRefObject - it cannot cross an AppDomain boundary
// by reference, so the host cannot `new` it up or set it as an ElementHost.Child directly.
//
// Instead: this class creates a real, self-contained, borderless top-level Window - the
// exact same "own dedicated WPF thread via WpfAppManager" trick every BaseWindow-derived
// dialog in this migration already uses - whose Content is GLBalanceConfigurator, and
// exposes only its native window handle (an IntPtr; a blittable value that crosses an
// AppDomain boundary in the same process safely, unlike a live object reference) via
// IGLSenseAddin.CreateConfiguratorPaneContent(). The host (GLSense\GLConfiguratorPane.cs)
// then:
//   1. Win32 SetParent's that handle into its own WinForms panel.
//   2. Rewrites its window style bits (WS_POPUP -> WS_CHILD, drops WS_CAPTION/
//      WS_THICKFRAME) so it renders as embedded content instead of a floating window.
//   3. Keeps it in sync via MoveWindow on resize.
//   4. AttachThreadInput's the two threads so keyboard focus/Tab-navigation flows into
//      the reparented window correctly (it's still pumped by Addin.Core's own WPF
//      thread, not the host's/Excel's main STA thread).
//
// This keeps GLBalanceConfigurator/GLConfiguratorViewModel fully hot-reloadable (the
// whole point of the two-AppDomain architecture), at the cost of this one bridge class
// plus the host-side Win32 interop in GLConfiguratorPane.cs - there is no other novel
// infrastructure needed anywhere else in this project for task panes specifically.
using GLSense.Addin.Core.Infrastructure;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Interop;

namespace GLSense.Addin.Core.Views
{
    public static class ConfiguratorPaneHost
    {
        // OISR-23122: Add-in Express creates one task pane per Excel window (SDI), so one configurator per pane.
        // A single shared window was re-parented into whichever pane embedded last, leaving the other pane blank.
        private sealed class PaneContent
        {
            public Window Window;
            public GLBalanceConfigurator Content;
            public IntPtr Hwnd;
            public double AppliedScale = 1.0;
        }

        private static readonly List<PaneContent> _panes = new List<PaneContent>();
        private static readonly object _lock = new object();

        [DllImport("user32.dll")] private static extern IntPtr GetParent(IntPtr hWnd);
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);
        [DllImport("user32.dll")] [return: MarshalAs(UnmanagedType.Bool)] private static extern bool IsWindow(IntPtr hWnd);
        private const uint GA_ROOT = 2;

        // Drops configurators whose pane was destroyed (workbook window closed: the child window goes with it).
        private static void PruneDestroyed() => _panes.RemoveAll(p => p.Hwnd == IntPtr.Zero || !IsWindow(p.Hwnd));

        /// <summary>The configurator embedded in the active Excel window's pane; else the newest one.</summary>
        private static PaneContent GetActive()
        {
            lock (_lock)
            {
                PruneDestroyed();
                if (_panes.Count == 0)
                    return null;

                IntPtr excel = ServiceLocator.ExcelHandle;
                PaneContent match = _panes.FirstOrDefault(p => GetAncestor(p.Hwnd, GA_ROOT) == excel);
                if (match != null)
                    return match;

                ServiceLocator.Logger?.LogDebug($"ConfiguratorPaneHost.GetActive: no configurator in Excel window {excel} (roots: {string.Join(", ", _panes.Select(p => GetAncestor(p.Hwnd, GA_ROOT)))}) - using the newest.");
                return _panes[_panes.Count - 1];
            }
        }

        /// <summary>
        /// Called by each pane's HandleCreated (one pane per Excel window). Reuses a configurator that isn't
        /// embedded in a live pane (e.g. RibFSG toggled the pane closed and reopened); otherwise creates a new
        /// Window, so every Excel window's pane has its own.
        /// </summary>
        public static IntPtr CreateContent()
        {
            ServiceLocator.Logger?.LogDebug("ConfiguratorPaneHost.CreateContent invoked");
            lock (_lock)
            {
                PruneDestroyed();
                PaneContent free = _panes.FirstOrDefault(p => GetParent(p.Hwnd) == IntPtr.Zero);
                if (free != null)
                {
                    ServiceLocator.Logger?.LogDebug($"ConfiguratorPaneHost.CreateContent: unembedded window found, reusing handle={free.Hwnd}");
                    return free.Hwnd;
                }

                IntPtr handle = IntPtr.Zero;

                Utilities.WpfAppManager.InvokeOnWpfThread(() =>
                {
                    try
                    {
                        var pane = new PaneContent { Content = new GLBalanceConfigurator() };
                        pane.Content.OnCloseRequested += OnContentCloseRequested;

                        pane.Window = new Window
                        {
                            Content = pane.Content,
                            WindowStyle = WindowStyle.None,
                            ResizeMode = ResizeMode.NoResize,
                            ShowInTaskbar = false,
                            // ShowActivated=false, matching WindowLoadingPlaceholder's
                            // already-proven-safe pattern for the same class of problem:
                            // Show() briefly creates this as a genuine, independent
                            // top-level window before the host's SetParent/WS_CHILD
                            // rewrite below turns it into a child of the task pane -
                            // without this, that window is transiently activatable/
                            // foreground, which is what let it flash into the taskbar/
                            // Alt-Tab despite ShowInTaskbar=false (ghost-window bug,
                            // same root cause as the WpfWarmup ghost-window bug this
                            // project already fixed once for a different mechanism).
                            ShowActivated = false,
                            AllowsTransparency = false,
                            SizeToContent = SizeToContent.Manual,
                            // Off-screen until the host SetParent's + MoveWindow's this
                            // into its panel - avoids a visible flash at the primary
                            // monitor's origin before it's docked into place.
                            Left = -32000,
                            Top = -32000,
                            Width = 600,
                            Height = 400
                        };

                        // Show() (even off-screen) is the well-tested path for this kind
                        // of embedding recipe - it fully pumps the Window through Loaded/
                        // render initialization before the host reparents its HWND, unlike
                        // relying on WindowInteropHelper.EnsureHandle() alone.
                        pane.Window.Show();

                        pane.Window.SizeChanged += (s, e) => SyncContentScale(pane);

                        handle = new WindowInteropHelper(pane.Window).Handle;
                        pane.Hwnd = handle;
                        _panes.Add(pane);
                        ServiceLocator.Logger?.LogDebug($"ConfiguratorPaneHost.CreateContent: new window created, handle={handle} (configurators: {_panes.Count})");
                    }
                    catch (Exception ex)
                    {
                        ServiceLocator.Logger?.LogException(ex, "ConfiguratorPaneHost.CreateContent");
                        handle = IntPtr.Zero;
                    }
                });

                return handle;
            }
        }

        // OISR-23017: this window keeps the DPI it was created with and, once re-parented as a child of the pane,
        // never gets WM_DPICHANGED - so after a display-scale change with Excel open the content was drawn at the
        // old scale (too small at 100->150, too big and cut off at 150->100). The pane resizes on a scale change
        // (MoveWindow -> SizeChanged here), so rescale the content by monitor DPI / the DPI WPF draws this window
        // at (1.0 = no transform when they agree). Its DPI awareness itself is left alone: SetParent between
        // windows of different awareness can fail.
        private static void SyncContentScale(PaneContent pane)
        {
            try
            {
                IntPtr hwnd = pane.Hwnd;
                uint monitorDpi = Helpers.DpiAwarenessHelper.GetMonitorDpi(hwnd);
                Helpers.DpiAwarenessHelper.LogIfDpiChanged(monitorDpi, "Balance Configurator pane");

                double wpfDpi = System.Windows.Media.VisualTreeHelper.GetDpi(pane.Window).PixelsPerInchX;
                if (monitorDpi == 0 || wpfDpi <= 0)
                    return;

                double scale = monitorDpi / wpfDpi;
                if (Math.Abs(scale - pane.AppliedScale) < 0.01)
                    return;

                pane.AppliedScale = scale;
                pane.Content.LayoutTransform = Math.Abs(scale - 1.0) < 0.01
                    ? System.Windows.Media.Transform.Identity
                    : new System.Windows.Media.ScaleTransform(scale, scale);
                ServiceLocator.Logger?.LogDebug($"ConfiguratorPaneHost.SyncContentScale: content scale {scale:0.###} (monitor {monitorDpi} DPI, WPF {wpfDpi:0} DPI)");
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "ConfiguratorPaneHost.SyncContentScale");
            }
        }

        private static void OnContentCloseRequested()
        {
            try
            {
                ServiceLocator.RibbonController?.HideConfiguratorPane();
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "ConfiguratorPaneHost.OnContentCloseRequested");
            }
        }

        /// <summary>Old monolith's GLConfiguratorPane.RelaunchPane(). Ported from
        /// FinalWorkingCode's identical showBusyOverlay fix.</summary>
        public static void Relaunch(bool showBusyOverlay = true)
        {
            ServiceLocator.Logger?.LogDebug($"ConfiguratorPaneHost.Relaunch invoked (showBusyOverlay={showBusyOverlay})");
            var content = GetActive()?.Content;
            if (content == null)
            {
                ServiceLocator.Logger?.LogDebug("ConfiguratorPaneHost.Relaunch: no existing content, nothing to relaunch");
                return;
            }

            try
            {
                Utilities.WpfAppManager.InvokeOnWpfThread(() =>
                {
                    // Fire-and-forget: ReLoadConfigurator is async (network + UI work);
                    // this call is dispatched fire-and-forget from OnRibbonAction/host
                    // event handlers the same way every other Group C-G ribbon action is.
                    _ = content.ReLoadConfigurator(showBusyOverlay);
                });
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "ConfiguratorPaneHost.Relaunch");
            }
        }

        /// <summary>Old monolith's GLConfiguratorPane.ResetPaneReference().</summary>
        public static void ResetReference()
        {
            ServiceLocator.Logger?.LogDebug("ConfiguratorPaneHost.ResetReference invoked");
            if (GetActive() == null)
            {
                ServiceLocator.Logger?.LogDebug("ConfiguratorPaneHost.ResetReference: no existing content, nothing to reset");
                return;
            }

            try
            {
                Utilities.WpfAppManager.InvokeOnWpfThread(() =>
                {
                    GLBalanceConfigurator.ResetCellReference();
                });
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "ConfiguratorPaneHost.ResetReference");
            }
        }

        /// <summary>
        /// Old monolith's GLConfiguratorPane.HasSavedConfigurationSelected() (ported as a
        /// method here rather than a property - IGLSenseAddin is a plain method-based
        /// cross-AppDomain contract). InvokeOnWpfThread's Dispatcher.Invoke is synchronous,
        /// so capturing the result into a local from inside the lambda and returning it
        /// afterward is safe - the call blocks until the WPF thread has actually run it.
        /// Returns false (safe default) if the configurator content hasn't been created yet.
        /// </summary>
        public static bool HasSavedConfigurationSelected()
        {
            var content = GetActive()?.Content;
            if (content == null)
                return false;

            bool result = false;
            try
            {
                Utilities.WpfAppManager.InvokeOnWpfThread(() =>
                {
                    result = content.HasSavedConfigurationSelected;
                });
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "ConfiguratorPaneHost.HasSavedConfigurationSelected");
            }
            return result;
        }

        /// <summary>
        /// Tears down the hosted Window - used at Shutdown/logoff and before a hot-reload
        /// swap so the outgoing AppDomain's Window doesn't linger reparented inside the
        /// host's still-alive task pane.
        /// </summary>
        public static void Close()
        {
            ServiceLocator.Logger?.LogDebug("ConfiguratorPaneHost.Close invoked");
            lock (_lock)
            {
                if (_panes.Count == 0)
                {
                    ServiceLocator.Logger?.LogDebug("ConfiguratorPaneHost.Close: no existing window, nothing to close");
                    return;
                }

                var windowsToClose = _panes.Select(p => p.Window).ToList();
                _panes.Clear();
                foreach (var windowToClose in windowsToClose)
                {
                    try
                    {
                        Utilities.WpfAppManager.InvokeOnWpfThread(() =>
                        {
                            windowToClose.Close();
                        });
                    }
                    catch (Exception ex)
                    {
                        ServiceLocator.Logger?.LogException(ex, "ConfiguratorPaneHost.Close");
                    }
                }
            }
        }
    }
}
