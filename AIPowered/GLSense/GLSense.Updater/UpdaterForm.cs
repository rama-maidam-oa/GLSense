using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace GLSense.Updater
{
    /// <summary>
    /// Waits for every Excel of this Windows session to exit, runs msiexec for each MSI, writes result.json and
    /// optionally reopens Excel. Spec "User interface" section 4. Excel is never ended by this program.
    /// </summary>
    internal sealed class UpdaterForm : Form
    {
        private static readonly TimeSpan ExcelWaitLimit = TimeSpan.FromMinutes(10);
        private const int BusyRetries = 3;
        private static readonly TimeSpan BusyRetryDelay = TimeSpan.FromSeconds(20);

        private readonly UpdaterOptions _o;
        private readonly string _logFile;
        private readonly DateTime _started = DateTime.Now;
        private readonly List<Label> _stepMarks = new List<Label>();
        private readonly List<Label> _steps = new List<Label>();
        private readonly Label _status = new Label();
        private readonly ProgressBar _progress = new ProgressBar();
        private readonly Button _cancel = new Button();
        private readonly Button _openFolder = new Button();
        private readonly Button _close = new Button();
        private bool _cancelRequested;
        private bool _installing;
        private bool _finished;

        public int ExitCode { get; private set; } = 1;

        public UpdaterForm(UpdaterOptions o)
        {
            _o = o;
            _logFile = Path.Combine(o.LogDir, $"updater_{_started:yyyyMMdd_HHmmss}.log");
            BuildUi();
        }

        private string Products => string.Join(" and ", _o.Msis.Select(m => m.Product));

        private void BuildUi()
        {
            Text = "Updating " + Products;
            Font = new Font("Segoe UI", 9.75f);
            AutoScaleMode = AutoScaleMode.Dpi;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            TopMost = true;   // Excel is closing; keep this visible
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;
            Padding = new Padding(16);
            try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

            var panel = new FlowLayoutPanel { FlowDirection = FlowDirection.TopDown, AutoSize = true, WrapContents = false };
            var title = new Label { Text = "Updating " + Products, AutoSize = true, Font = new Font(Font.FontFamily, 12f, FontStyle.Bold), Margin = new Padding(0, 0, 0, 10) };
            panel.Controls.Add(title);

            AddStep(panel, "Close Excel");
            foreach (var m in _o.Msis) AddStep(panel, "Installing " + m.Product);
            if (_o.Relaunch) AddStep(panel, "Reopening Excel");

            _status.AutoSize = true;
            _status.MaximumSize = new Size(420, 0);
            _status.Margin = new Padding(0, 12, 0, 6);
            panel.Controls.Add(_status);

            _progress.Style = ProgressBarStyle.Marquee;
            _progress.Width = 420;
            panel.Controls.Add(_progress);

            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = false, Width = 420, Height = 40, Margin = new Padding(0, 12, 0, 0) };
            foreach (var b in new[] { _close, _cancel, _openFolder }) { b.AutoSize = true; b.Padding = new Padding(8, 2, 8, 2); buttons.Controls.Add(b); }
            _cancel.Text = "Cancel";
            _close.Text = "Close";
            _openFolder.Text = "Open folder";
            _close.Visible = _openFolder.Visible = false;
            _cancel.Click += (s, e) => { _cancelRequested = true; _cancel.Enabled = false; _status.Text = "Cancelling..."; };
            _close.Click += (s, e) => Close();
            _openFolder.Click += (s, e) => OpenFolder(Path.GetDirectoryName(_o.Msis[0].Path));
            panel.Controls.Add(buttons);
            Controls.Add(panel);

            Shown += async (s, e) => await RunAsync();
            FormClosing += (s, e) =>
            {
                if (_finished) return;
                e.Cancel = true;                                 // a result file must always be written
                if (!_installing) { _cancelRequested = true; _cancel.Enabled = false; }   // X while waiting = Cancel
            };
        }

        private void AddStep(Control parent, string text)
        {
            var row = new FlowLayoutPanel { FlowDirection = FlowDirection.LeftToRight, AutoSize = true, WrapContents = false, Margin = new Padding(0, 1, 0, 1) };
            var mark = new Label { AutoSize = false, Width = 24, Height = 22, TextAlign = ContentAlignment.MiddleCenter, Margin = new Padding(0) };
            var label = new Label { Text = text, AutoSize = true, Margin = new Padding(4, 3, 0, 0), ForeColor = Color.DimGray };
            row.Controls.Add(mark);
            row.Controls.Add(label);
            _stepMarks.Add(mark);
            _steps.Add(label);
            parent.Controls.Add(row);
        }

        private enum StepState { Running, Done, Failed }

        private void SetStep(int index, StepState state)
        {
            if (index < 0 || index >= _steps.Count) return;
            var mark = _stepMarks[index];
            mark.Text = state == StepState.Running ? "\u25B6" : state == StepState.Done ? "\u2713" : "\u2717";
            mark.ForeColor = state == StepState.Running ? Color.FromArgb(0x2E, 0x86, 0xAB) : state == StepState.Done ? Color.SeaGreen : Color.Firebrick;
            _steps[index].ForeColor = state == StepState.Running ? SystemColors.ControlText : state == StepState.Done ? Color.SeaGreen : Color.Firebrick;
            _steps[index].Font = new Font(Font, state == StepState.Running ? FontStyle.Bold : FontStyle.Regular);
        }

        private async Task RunAsync()
        {
            var results = new List<MsiResult>();
            string outcome = Outcome.UpdaterError;
            MsiResult failed = null;
            string detail = null;
            int? eventId = null;
            try
            {
                Log($"Start. MSIs: {string.Join("; ", _o.Msis.Select(m => m.Product + "=" + m.Path))}; Excel PIDs from add-in: {_o.ExcelPids}; relaunch={_o.Relaunch}");
                var missing = _o.Msis.FirstOrDefault(m => !File.Exists(m.Path));
                if (missing != null)
                {
                    detail = "Installer file not found: " + missing.Path;
                    Finish(Outcome.UpdaterError, null, null, detail, results);
                    return;
                }

                // 1. Wait for Excel.
                SetStep(0, StepState.Running);
                string waitOutcome = await WaitForExcelToExitAsync();
                if (waitOutcome != null) { Finish(waitOutcome, null, null, null, results); return; }
                SetStep(0, StepState.Done);

                // 2. Install each MSI in order; stop at the first failure.
                _installing = true;
                _cancel.Enabled = false;
                for (int i = 0; i < _o.Msis.Count; i++)
                {
                    var m = _o.Msis[i];
                    SetStep(1 + i, StepState.Running);
                    _status.Text = $"Installing {m.Product}. This takes a minute or two.";
                    var r = await InstallAsync(m);
                    results.Add(r);
                    if (!Outcome.IsSuccess(r.Outcome))
                    {
                        SetStep(1 + i, StepState.Failed);
                        failed = r;
                        detail = Diagnosis.FirstMsiError(r.Log);
                        eventId = Diagnosis.AppLockerMsiBlocked(_started);
                        outcome = eventId.HasValue ? Outcome.InstallBlockedByPolicy : r.Outcome;
                        break;
                    }
                    SetStep(1 + i, StepState.Done);
                }
                _installing = false;
                if (failed == null)
                    outcome = results.Any(r => r.Outcome == Outcome.InstalledRestartNeeded) ? Outcome.InstalledRestartNeeded : Outcome.Installed;

                Finish(outcome, failed, eventId, detail, results);
            }
            catch (Exception ex)
            {
                _installing = false;
                Log("Unexpected error: " + ex);
                Finish(Outcome.UpdaterError, failed, eventId, ex.Message, results);
            }
        }

        /// <summary>Returns null when every Excel of this session has exited, else the outcome to stop with.</summary>
        private async Task<string> WaitForExcelToExitAsync()
        {
            DateTime deadline = DateTime.Now + ExcelWaitLimit;
            while (true)
            {
                int count = ExcelProcessCount();
                if (count == 0)
                {
                    _status.Text = "Excel closed.";
                    await Task.Delay(2000);   // let Windows release GLSense.dll
                    if (ExcelProcessCount() == 0) { Log("Excel has exited."); return null; }
                    continue;
                }
                if (_cancelRequested) { Log("Cancelled while waiting for Excel."); return Outcome.Cancelled; }
                _status.Text = $"Waiting for Excel to close ({count} still running). Save your work in Excel if it asks.";
                if (DateTime.Now > deadline)
                {
                    Log($"Excel still running after {ExcelWaitLimit.TotalMinutes} minutes.");
                    var answer = MessageBox.Show(this, "Excel is still running, so the update can't be installed yet." + Environment.NewLine +
                        "Close all Excel windows, then choose Retry. Choose Cancel to stop the update.",
                        Text, MessageBoxButtons.RetryCancel, MessageBoxIcon.Information);
                    if (answer != DialogResult.Retry) return Outcome.ExcelStillRunning;
                    deadline = DateTime.Now + ExcelWaitLimit;
                }
                await Task.Delay(1000);
            }
        }

        /// <summary>Excel processes in this Windows session (hidden automation instances count too: they load add-ins).</summary>
        internal static int ExcelProcessCount()
        {
            int session = Process.GetCurrentProcess().SessionId;
            int n = 0;
            foreach (var p in Process.GetProcessesByName("EXCEL"))
            {
                using (p) { try { if (p.SessionId == session && !p.HasExited) n++; } catch { n++; } }
            }
            return n;
        }

        private async Task<MsiResult> InstallAsync(MsiItem m)
        {
            var r = new MsiResult { Product = m.Product, Msi = m.Path };
            for (int attempt = 1; ; attempt++)
            {
                r.Log = Path.Combine(_o.LogDir, $"msi_{m.Product}_{DateTime.Now:yyyyMMdd_HHmmss}.log");
                string exe = Path.Combine(Environment.SystemDirectory, "msiexec.exe");
                string args = $"/i \"{m.Path}\" /passive /norestart /l*v \"{r.Log}\"";
                Log($"Running: {exe} {args}");
                r.ExitCode = await Task.Run(() =>
                {
                    using (var p = Process.Start(new ProcessStartInfo(exe, args) { UseShellExecute = false }))
                    {
                        p.WaitForExit();
                        return p.ExitCode;
                    }
                });
                r.Outcome = Outcome.FromExitCode(r.ExitCode);
                Log($"msiexec exit code {r.ExitCode} -> {r.Outcome}");
                if (r.Outcome != Outcome.InstallerBusy || attempt > BusyRetries) return r;
                _status.Text = "Another installation is running. Trying again shortly...";
                await Task.Delay(BusyRetryDelay);
            }
        }

        private void Finish(string outcome, MsiResult failed, int? eventId, string detail, List<MsiResult> results)
        {
            _finished = true;
            ExitCode = Outcome.IsSuccess(outcome) ? 0 : 1;
            Log($"Result: {outcome}" + (detail != null ? " - " + detail : "") + (eventId.HasValue ? $" (event {eventId})" : ""));
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(_o.ResultPath));
                File.WriteAllText(_o.ResultPath, ResultFile.ToJson(outcome, failed, eventId, detail, results), new UTF8Encoding(false));
            }
            catch (Exception ex) { Log("Could not write the result file: " + ex.Message); }

            _progress.Visible = false;
            _cancel.Visible = false;
            _close.Visible = true;
            _status.Text = Outcome.Message(outcome, failed?.Product ?? Products);

            if (Outcome.IsSuccess(outcome))
            {
                if (_o.Relaunch)
                {
                    int step = _steps.Count - 1;
                    SetStep(step, StepState.Running);
                    try { Process.Start(new ProcessStartInfo("excel.exe") { UseShellExecute = true }); SetStep(step, StepState.Done); }
                    catch (Exception ex) { Log("Could not reopen Excel: " + ex.Message); SetStep(step, StepState.Failed); }
                }
                var t = new Timer { Interval = 4000 };
                t.Tick += (s, e) => { t.Stop(); Close(); };
                t.Start();
            }
            else if (outcome != Outcome.Cancelled)
            {
                _status.Text += Environment.NewLine + "The installer was kept; GLSense shows the details next time Excel starts.";
                _openFolder.Visible = true;
            }
        }

        private void OpenFolder(string dir)
        {
            try { Process.Start(new ProcessStartInfo("explorer.exe", "\"" + dir + "\"") { UseShellExecute = true }); }
            catch (Exception ex) { Log("Could not open the folder: " + ex.Message); }
        }

        private void Log(string text)
        {
            try
            {
                Directory.CreateDirectory(_o.LogDir);
                File.AppendAllText(_logFile, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss.fff} {text}{Environment.NewLine}");
            }
            catch { /* logging must never stop the update */ }
        }
    }
}
