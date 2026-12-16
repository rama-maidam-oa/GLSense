using System;
using System.Windows;
using System.Windows.Threading;

namespace GLSense.Utilities
{
    public static class WpfAppManager
    {
        private static readonly object _lock = new object();
        private static bool _dispatcherInitialized = false;

        public static void EnsureApplication()
        {
            if (Application.Current != null)
            {
                return;
            }

            lock (_lock)
            {
                if (Application.Current == null)
                {
                    LogUtility.LogDebug("WpfAppManager.EnsureApplication: no Application.Current, creating dedicated WPF Application on this thread.");
                    Dispatcher _wpfDispatcher;

                    // This is Excel's own thread, and Office switches its DPI context back around every add-in
                    // call, so leaving Per-Monitor-V2 set here never held for later windows (OISR-23017). Each
                    // window is now created Per-Monitor-V2 where its HWND is made (DpiAwareWindow show helpers,
                    // placeholder, popups, the progress window's own thread); the context is only needed while
                    // WPF itself starts up and is restored afterwards (AIPowered CLAUDE.md 140).
                    DpiAwarenessHelper.EnableWpfPerMonitorScaling(); // OISR-23017 (no-op if AddinModule already set it)

                    Application app;
                    using (DpiAwarenessHelper.SetPerMonitorAware())
                    {
                        app = new Application
                        {
                            ShutdownMode = ShutdownMode.OnExplicitShutdown
                        };
                    }

                    // Store the dispatcher for later use
                    _wpfDispatcher = app.Dispatcher;

                    // Initialize dispatcher properly
                    if (!_dispatcherInitialized)
                    {
                        // Create a dummy control on the UI thread to initialize dispatcher
                        _wpfDispatcher.Invoke(() =>
                        {
                            var dummy = new System.Windows.Controls.Control();
                        });
                        _dispatcherInitialized = true;
                    }

                    app.DispatcherUnhandledException += OnDispatcherUnhandledException;
                    LogUtility.LogDebug("WpfAppManager.EnsureApplication: WPF Application created and dispatcher initialized.");
                }
            }
        }

        private static void OnDispatcherUnhandledException(object sender,
            DispatcherUnhandledExceptionEventArgs e)
        {
            LogUtility.LogException(e.Exception, "WpfAppManager.OnDispatcherUnhandledException", forceLog: true);
            if (e.Exception is System.IO.IOException)
            {
                // Don't mark as handled for IO exceptions so we can see them
            }
            else
            {
                e.Handled = true; // Prevent application crash for non-IO exceptions
            }
        }

        public static void InvokeOnWpfThread(Action action)
        {
            if (Application.Current != null)
            {
                var dispatcher = Application.Current.Dispatcher;
                if (dispatcher.CheckAccess())
                {
                    SafeExecute(action);
                }
                else
                {
                    dispatcher.Invoke(() => SafeExecute(action));
                }
            }
        }
        public static T InvokeOnWpfThread<T>(Func<T> func)
        {
            if (Application.Current != null)
            {
                var dispatcher = Application.Current.Dispatcher;
                if (dispatcher.CheckAccess())
                {
                    return SafeExecute(func);
                }
                else
                {
                    return dispatcher.Invoke(() => SafeExecute(func));
                }
            }
            return default(T);
        }

        private static T SafeExecute<T>(Func<T> func)
        {
            try
            {
                return func();
            }
            catch (System.IO.IOException ex)
            {
                LogUtility.LogException(ex, "WpfAppManager.SafeExecute<T> (IO, retrying)");
                // Retry once after a small delay
                System.Threading.Thread.Sleep(100);
                try
                {
                    return func();
                }
                catch (Exception retryEx)
                {
                    LogUtility.LogException(retryEx, "WpfAppManager.SafeExecute<T> (retry failed)");
                    throw;
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "WpfAppManager.SafeExecute<T>");
                throw;
            }
        }
        private static void SafeExecute(Action action)
        {
            try
            {
                action();
            }
            catch (System.IO.IOException ex)
            {
                LogUtility.LogException(ex, "WpfAppManager.SafeExecute (IO, retrying)");
                // Retry once after a small delay
                System.Threading.Thread.Sleep(100);
                try
                {
                    action();
                }
                catch (Exception retryEx)
                {
                    LogUtility.LogException(retryEx, "WpfAppManager.SafeExecute (retry failed)");
                    throw;
                }
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "WpfAppManager.SafeExecute");
                throw;
            }
        }
    }
}
