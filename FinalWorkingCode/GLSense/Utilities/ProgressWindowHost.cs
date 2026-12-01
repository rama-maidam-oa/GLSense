// ProgressWindowHost.cs (ported from AIPowered 11.1.3, 506a5e0 - AIPowered CLAUDE.md 112/114/119)
//
// Shows the Sheet/Book Refresh / Snapshot GLWaitWindow on one dedicated STA UI thread instead of the main WPF
// dispatcher. The main WPF dispatcher IS Excel's own thread (WpfAppManager.EnsureApplication runs there), so a progress
// window on it froze whenever the refresh kept Excel busy (formula collection, Dirty/Calculate). On this thread the window
// paints, updates its step text and elapsed time no matter what Excel is doing.
//
// Callers must reach the window only through win.Dispatcher (InvokeAsync/Invoke). The thread outlives a closed window
// (a late win.Dispatcher.InvokeAsync(RequestClose) after Cancel still runs) and stops itself 10 s after the last
// operation using it ends. Known limit: the window is owned by Excel's window, so a click on Cancel is handled only when
// Excel's thread pumps messages again (painting and timers are unaffected).

#nullable enable

using System;
using System.Threading;
using System.Windows.Threading;
using GLSense.Helpers;
using GLSense.Views;

namespace GLSense.Utilities
{
    internal static class ProgressWindowHost
    {
        private static readonly object _lock = new object();
        private static Dispatcher? _dispatcher;
        private static Thread? _thread;
        // Operations that may still talk to their window; the thread stops only after this stays 0 for IdleShutdownDelay.
        private static int _leases;
        // Bumped by Shutdown(): a lease taken before it must not be released against the next thread's count.
        private static int _generation;
        private static DispatcherTimer? _idleTimer; // lives on the progress thread
        private static readonly TimeSpan IdleShutdownDelay = TimeSpan.FromSeconds(10);

        /// <summary>
        /// Creates a GLWaitWindow on the progress UI thread and shows it un-activated (so it never waits on a busy Excel),
        /// owned by the active Excel window. Returns null if it could not be created. The window holds the thread until
        /// <paramref name="cts"/> is disposed (the operation ended), or, without a cts, until the window closes.
        /// </summary>
        internal static GLWaitWindow? Show(CancellationHelper? cts)
        {
            bool leased = false;
            try
            {
                Dispatcher dispatcher;
                int generation;
                lock (_lock)
                {
                    dispatcher = GetDispatcher();
                    _leases++;
                    generation = _generation;
                    leased = true;
                }
                // Read here on the caller's (Excel's) thread: the window is owned by the active workbook's window.
                IntPtr excelWindow = IntPtr.Zero;
                try { excelWindow = (IntPtr)AppState.Instance.ExcelApp.Hwnd; }
                catch (Exception ex) { LogUtility.LogDebug($"ProgressWindowHost: Excel window handle unavailable: {ex.Message}"); }

                GLWaitWindow win = dispatcher.Invoke(() =>
                {
                    _idleTimer?.Stop();
                    return new GLWaitWindow(cts) { ShowActivated = false };
                });

                int released = 0;
                void ReleaseOnce() { if (Interlocked.Exchange(ref released, 1) == 0) ReleaseLease(generation); }
                if (cts != null) cts.OnDisposed(ReleaseOnce);
                else win.Closed += (_, __) => ReleaseOnce();
                leased = false; // owned by the callback now

                // Shown asynchronously: Excel's thread doesn't wait for the first paint, and the caller's own
                // win.Dispatcher.InvokeAsync updates queue up behind it in order.
                _ = dispatcher.InvokeAsync(() =>
                {
                    try
                    {
                        win.ShowWithOwner(excelWindow);
                        win.StartMonitoring();
                    }
                    catch (Exception ex)
                    {
                        LogUtility.LogException(ex, "ProgressWindowHost.Show: showing the progress window failed");
                    }
                });
                return win;
            }
            catch (Exception ex)
            {
                if (leased) ReleaseLease(_generation);
                LogUtility.LogException(ex, "ProgressWindowHost.Show: creating the progress window failed");
                return null;
            }
        }

        private static void ReleaseLease(int generation)
        {
            Dispatcher? dispatcher;
            lock (_lock)
            {
                if (generation != _generation) return; // that thread was already shut down
                if (--_leases > 0) return;
                dispatcher = _dispatcher;
            }
            // Start (or restart) the idle countdown on the progress thread itself.
            _ = dispatcher?.InvokeAsync(() =>
            {
                if (_idleTimer == null)
                {
                    _idleTimer = new DispatcherTimer(DispatcherPriority.Background) { Interval = IdleShutdownDelay };
                    _idleTimer.Tick += (_, __) =>
                    {
                        _idleTimer!.Stop();
                        lock (_lock)
                        {
                            if (_leases > 0) return; // a new window arrived meanwhile
                            _dispatcher = null;      // the next Show starts a fresh thread
                            _thread = null;
                        }
                        _idleTimer = null;
                        LogUtility.LogDebug("ProgressWindowHost: progress UI thread idle - stopping it.");
                        Dispatcher.CurrentDispatcher.BeginInvokeShutdown(DispatcherPriority.Background);
                    };
                }
                _idleTimer.Stop();
                _idleTimer.Start();
            });
        }

        private static Dispatcher GetDispatcher()
        {
            lock (_lock)
            {
                if (_dispatcher != null && !_dispatcher.HasShutdownStarted)
                    return _dispatcher;

                Dispatcher? created = null;
                Exception? startError = null;
                using (var ready = new ManualResetEventSlim(false))
                {
                    var thread = new Thread(() =>
                    {
                        try
                        {
                            DpiAwarenessHelper.SetPerMonitorAware(); // kept for the thread's life, as on the main WPF thread
                            created = Dispatcher.CurrentDispatcher;
                            SynchronizationContext.SetSynchronizationContext(new DispatcherSynchronizationContext(created));
                        }
                        catch (Exception ex)
                        {
                            startError = ex;
                        }
                        finally
                        {
                            ready.Set();
                        }

                        if (startError != null) return;
                        try
                        {
                            Dispatcher.Run();
                        }
                        catch (Exception ex)
                        {
                            LogUtility.LogException(ex, "ProgressWindowHost: progress UI thread stopped with an error");
                        }
                    })
                    {
                        IsBackground = true,
                        Name = "GLSense progress UI"
                    };
                    thread.SetApartmentState(ApartmentState.STA);
                    thread.Start();
                    ready.Wait();
                    _thread = thread;
                }

                if (created == null)
                    throw new InvalidOperationException("Progress UI thread failed to start.", startError);

                _dispatcher = created;
                LogUtility.LogDebug("ProgressWindowHost: progress UI thread started.");
                return _dispatcher;
            }
        }

        /// <summary>Stops the progress UI thread now (add-in shutdown); waits up to 2 s for it to end.</summary>
        internal static void Shutdown()
        {
            Dispatcher? dispatcher;
            Thread? thread;
            lock (_lock)
            {
                dispatcher = _dispatcher;
                thread = _thread;
                _dispatcher = null;
                _thread = null;
                _leases = 0;
                _generation++;
            }
            if (dispatcher == null) return;
            try
            {
                if (!dispatcher.HasShutdownStarted)
                    dispatcher.BeginInvokeShutdown(DispatcherPriority.Send);
                bool ended = thread == null || thread.Join(2000);
                LogUtility.LogDebug($"ProgressWindowHost.Shutdown: progress UI thread {(ended ? "stopped" : "still running after 2 s")}.");
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex, "ProgressWindowHost.Shutdown");
            }
        }
    }
}
