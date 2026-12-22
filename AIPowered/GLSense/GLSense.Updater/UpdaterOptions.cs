using System;
using System.Collections.Generic;

namespace GLSense.Updater
{
    /// <summary>One installer to run: product name for the window, MSI path.</summary>
    internal sealed class MsiItem
    {
        public string Product;
        public string Path;
    }

    /// <summary>
    /// Command line, written by GLSense.Addin.Core:
    ///   --msi "GLSense=C:\...\OrbitGLSense.msi" [--msi "XLEdge=C:\...\OrbitXLEdge.msi"]
    ///   --result "...\result.json" --started "...\started.flag" --log-dir "...\" [--excel-pids "12,34"] [--relaunch]
    ///   --self-test
    /// </summary>
    internal sealed class UpdaterOptions
    {
        public readonly List<MsiItem> Msis = new List<MsiItem>();
        public string ResultPath;
        public string StartedPath;
        public string LogDir;
        public string ExcelPids = "";
        public bool Relaunch;
        public bool SelfTest;

        /// <summary>Returns null and an error text when the arguments are unusable.</summary>
        public static UpdaterOptions Parse(string[] args, out string error)
        {
            error = null;
            var o = new UpdaterOptions();
            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i];
                string Next()
                {
                    if (i + 1 >= args.Length) throw new ArgumentException($"{a} needs a value");
                    return args[++i];
                }
                try
                {
                    switch (a.ToLowerInvariant())
                    {
                        case "--msi":
                            string v = Next();
                            int eq = v.IndexOf('=');
                            if (eq <= 0 || eq == v.Length - 1) throw new ArgumentException($"--msi must be Product=Path, got '{v}'");
                            o.Msis.Add(new MsiItem { Product = v.Substring(0, eq).Trim(), Path = v.Substring(eq + 1).Trim() });
                            break;
                        case "--result": o.ResultPath = Next(); break;
                        case "--started": o.StartedPath = Next(); break;
                        case "--log-dir": o.LogDir = Next(); break;
                        case "--excel-pids": o.ExcelPids = Next(); break;
                        case "--relaunch": o.Relaunch = true; break;
                        case "--self-test": o.SelfTest = true; break;
                        default: throw new ArgumentException($"Unknown argument '{a}'");
                    }
                }
                catch (ArgumentException ex)
                {
                    error = ex.Message;
                    return null;
                }
            }
            if (o.SelfTest) return o;
            if (o.Msis.Count == 0) error = "No --msi given";
            else if (string.IsNullOrWhiteSpace(o.ResultPath)) error = "No --result given";
            else if (string.IsNullOrWhiteSpace(o.LogDir)) error = "No --log-dir given";
            return error == null ? o : null;
        }

        /// <summary>Started flag path from raw args, so it can be written even if the rest doesn't parse.</summary>
        public static string FindStartedPath(string[] args)
        {
            for (int i = 0; i + 1 < args.Length; i++)
                if (string.Equals(args[i], "--started", StringComparison.OrdinalIgnoreCase)) return args[i + 1];
            return null;
        }
    }
}
