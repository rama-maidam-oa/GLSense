using System;
using System.IO;
using System.Text;

namespace GLSense.Updater
{
    /// <summary>
    /// GLSense.Updater.exe --self-test [--result file]: checks exit-code mapping, JSON escaping and argument parsing.
    /// Writes PASS/FAIL lines to %TEMP%\GLSense.Updater.selftest.txt; exit code 0 = all passed.
    /// </summary>
    internal static class SelfTest
    {
        public static int Run()
        {
            var log = new StringBuilder();
            int failures = 0;
            void Check(string name, bool ok) { log.AppendLine((ok ? "PASS " : "FAIL ") + name); if (!ok) failures++; }

            Check("0 -> Installed", Outcome.FromExitCode(0) == Outcome.Installed);
            Check("3010 -> InstalledRestartNeeded", Outcome.FromExitCode(3010) == Outcome.InstalledRestartNeeded);
            Check("1641 -> InstalledRestartNeeded", Outcome.FromExitCode(1641) == Outcome.InstalledRestartNeeded);
            Check("1602 -> Cancelled", Outcome.FromExitCode(1602) == Outcome.Cancelled);
            Check("1618 -> InstallerBusy", Outcome.FromExitCode(1618) == Outcome.InstallerBusy);
            Check("1625 -> InstallBlockedByPolicy", Outcome.FromExitCode(1625) == Outcome.InstallBlockedByPolicy);
            Check("1260 -> InstallBlockedByPolicy", Outcome.FromExitCode(1260) == Outcome.InstallBlockedByPolicy);
            Check("1603 -> InstallFailed", Outcome.FromExitCode(1603) == Outcome.InstallFailed);
            Check("-1 -> InstallFailed", Outcome.FromExitCode(-1) == Outcome.InstallFailed);
            Check("IsSuccess", Outcome.IsSuccess(Outcome.Installed) && Outcome.IsSuccess(Outcome.InstalledRestartNeeded) && !Outcome.IsSuccess(Outcome.InstallFailed));

            Check("json escape", ResultFile.Str("a\"b\\c\nd\u0001") == "\"a\\\"b\\\\c\\nd\\u0001\"");
            Check("json null", ResultFile.Str(null) == "null");
            string json = ResultFile.ToJson(Outcome.InstallFailed, new MsiResult { Product = "GLSense", Msi = @"C:\x\a.msi", Log = @"C:\x\l.log", ExitCode = 1603, Outcome = Outcome.InstallFailed },
                1234, "Error 1925.", new[] { new MsiResult { Product = "GLSense", ExitCode = 1603, Outcome = Outcome.InstallFailed, Log = @"C:\x\l.log" } });
            Check("json has fields", json.Contains("\"outcome\": \"InstallFailed\"") && json.Contains("\"exitCode\": 1603") && json.Contains("\"eventId\": 1234") && json.Contains(@"C:\\x\\a.msi"));
            Check("json empty products", ResultFile.ToJson(Outcome.Cancelled, null, null, null, new MsiResult[0]).Contains("\"products\": []"));

            var o = UpdaterOptions.Parse(new[] { "--msi", @"GLSense=C:\a b\x.msi", "--msi", @"XLEdge=C:\y.msi", "--result", "r.json", "--log-dir", "L", "--relaunch", "--excel-pids", "1,2" }, out string err);
            Check("parse ok", o != null && err == null && o.Msis.Count == 2 && o.Msis[0].Product == "GLSense" && o.Msis[0].Path == @"C:\a b\x.msi" && o.Relaunch && o.ExcelPids == "1,2");
            Check("parse bad msi", UpdaterOptions.Parse(new[] { "--msi", "nameonly", "--result", "r", "--log-dir", "L" }, out err) == null && err != null);
            Check("parse unknown", UpdaterOptions.Parse(new[] { "--bogus" }, out err) == null);
            Check("parse missing value", UpdaterOptions.Parse(new[] { "--result" }, out err) == null);
            Check("parse needs msi", UpdaterOptions.Parse(new[] { "--result", "r", "--log-dir", "L" }, out err) == null);
            Check("started path", UpdaterOptions.FindStartedPath(new[] { "--x", "--started", "s.flag" }) == "s.flag");

            log.AppendLine(failures == 0 ? "ALL PASSED" : failures + " FAILED");
            try { File.WriteAllText(Path.Combine(Path.GetTempPath(), "GLSense.Updater.selftest.txt"), log.ToString()); } catch { }
            return failures == 0 ? 0 : 1;
        }
    }
}
