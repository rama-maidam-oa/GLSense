using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace GLSense.Updater
{
    internal static class Program
    {
        [DllImport("user32.dll")] private static extern bool SetProcessDpiAwarenessContext(IntPtr value);
        [DllImport("user32.dll")] private static extern bool SetProcessDPIAware();

        /// <summary>Exit code: 0 installed, 1 not installed (see result.json), 2 bad arguments, self-test 0/1.</summary>
        [STAThread]
        private static int Main(string[] args)
        {
            // First thing: tell the add-in we are running. If this file never appears, something blocked us
            // and the add-in keeps Excel open (spec decision 5).
            string started = UpdaterOptions.FindStartedPath(args);
            if (!string.IsNullOrWhiteSpace(started))
            {
                try { File.WriteAllText(started, DateTime.Now.ToString("o")); } catch { }
            }

            var o = UpdaterOptions.Parse(args, out string error);
            if (o == null)
            {
                MessageBox.Show("The GLSense update could not be started: " + error, "GLSense Updater", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return 2;
            }
            if (o.SelfTest) return SelfTest.Run();

            try { if (!SetProcessDpiAwarenessContext(new IntPtr(-4))) SetProcessDPIAware(); }   // Per-Monitor V2
            catch (EntryPointNotFoundException) { SetProcessDPIAware(); }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            using (var form = new UpdaterForm(o))
            {
                Application.Run(form);
                return form.ExitCode;
            }
        }
    }
}
