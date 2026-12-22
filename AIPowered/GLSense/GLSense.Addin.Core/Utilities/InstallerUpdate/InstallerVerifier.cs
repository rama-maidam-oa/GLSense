// OISR-23238: checks a downloaded installer before anything runs it.
// Size and SHA256 (when the server sent them) and the Authenticode signature: valid, and signed by Orbit Analytics.
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

namespace GLSense.Addin.Core.Utilities.InstallerUpdate
{
    internal sealed class VerifyResult
    {
        public string Outcome;      // null = OK, else QuarantinedBySecurity / VerificationFailed
        public string Detail;
        public string Sha256;
        public string Signer;
    }

    internal static class InstallerVerifier
    {
        public const string PublisherPrefix = "Orbit Analytics";

        public static VerifyResult Verify(string path, long? expectedSize, string expectedSha256)
        {
            var r = new VerifyResult();
            try
            {
                if (!File.Exists(path))
                    return Fail(r, InstallerOutcome.QuarantinedBySecurity, "The downloaded file is gone.");
                long size = new FileInfo(path).Length;
                using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                using (var sha = SHA256.Create())
                    r.Sha256 = BitConverter.ToString(sha.ComputeHash(fs)).Replace("-", "");

                if (expectedSize.HasValue && expectedSize.Value > 0 && size != expectedSize.Value)
                    return Fail(r, InstallerOutcome.VerificationFailed, $"Size {size} bytes, expected {expectedSize.Value}.");
                if (!string.IsNullOrWhiteSpace(expectedSha256) &&
                    !string.Equals(r.Sha256, expectedSha256.Trim(), StringComparison.OrdinalIgnoreCase))
                    return Fail(r, InstallerOutcome.VerificationFailed, $"SHA256 {r.Sha256}, expected {expectedSha256.Trim()}.");

                uint trust = WinTrust.VerifyFile(path);
                if (trust != 0)
                    return Fail(r, InstallerOutcome.VerificationFailed, $"Signature check failed (0x{trust:X8}).");

                using (var cert = new X509Certificate2(X509Certificate.CreateFromSignedFile(path)))
                    r.Signer = cert.GetNameInfo(X509NameType.SimpleName, false);
                if (r.Signer == null || !r.Signer.StartsWith(PublisherPrefix, StringComparison.OrdinalIgnoreCase))
                    return Fail(r, InstallerOutcome.VerificationFailed, $"Signed by '{r.Signer}', not by {PublisherPrefix}.");
                return r;
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                // The file vanished or is locked between download and check: antivirus at work.
                return Fail(r, InstallerOutcome.QuarantinedBySecurity, ex.Message);
            }
            catch (Exception ex)
            {
                return Fail(r, InstallerOutcome.VerificationFailed, $"{ex.GetType().Name}: {ex.Message}");
            }
        }

        private static VerifyResult Fail(VerifyResult r, string outcome, string detail)
        {
            r.Outcome = outcome;
            r.Detail = detail;
            return r;
        }

        private static class WinTrust
        {
            private static readonly Guid GenericVerifyV2 = new Guid("00AAC56B-CD44-11d0-8CC2-00C04FC295EE");

            [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
            private struct WINTRUST_FILE_INFO
            {
                public uint cbStruct;
                [MarshalAs(UnmanagedType.LPWStr)] public string pcwszFilePath;
                public IntPtr hFile;
                public IntPtr pgKnownSubject;
            }

            [StructLayout(LayoutKind.Sequential)]
            private struct WINTRUST_DATA
            {
                public uint cbStruct;
                public IntPtr pPolicyCallbackData;
                public IntPtr pSIPClientData;
                public uint dwUIChoice;           // 2 = WTD_UI_NONE
                public uint fdwRevocationChecks;  // 0 = WTD_REVOKE_NONE
                public uint dwUnionChoice;        // 1 = WTD_CHOICE_FILE
                public IntPtr pFile;
                public uint dwStateAction;        // 0 = WTD_STATEACTION_IGNORE
                public IntPtr hWVTStateData;
                public IntPtr pwszURLReference;
                public uint dwProvFlags;
                public uint dwUIContext;
                public IntPtr pSignatureSettings;
            }

            [DllImport("wintrust.dll", CharSet = CharSet.Unicode)]
            private static extern uint WinVerifyTrust(IntPtr hwnd, [MarshalAs(UnmanagedType.LPStruct)] Guid action, IntPtr data);

            /// <summary>0 = trusted signature; else the WinVerifyTrust error (e.g. 0x800B0100 no signature).</summary>
            public static uint VerifyFile(string path)
            {
                var file = new WINTRUST_FILE_INFO { cbStruct = (uint)Marshal.SizeOf(typeof(WINTRUST_FILE_INFO)), pcwszFilePath = path };
                IntPtr pFile = Marshal.AllocHGlobal(Marshal.SizeOf(file));
                IntPtr pData = IntPtr.Zero;
                try
                {
                    Marshal.StructureToPtr(file, pFile, false);
                    var data = new WINTRUST_DATA
                    {
                        cbStruct = (uint)Marshal.SizeOf(typeof(WINTRUST_DATA)),
                        dwUIChoice = 2,
                        fdwRevocationChecks = 0,
                        dwUnionChoice = 1,
                        pFile = pFile
                    };
                    pData = Marshal.AllocHGlobal(Marshal.SizeOf(data));
                    Marshal.StructureToPtr(data, pData, false);
                    return WinVerifyTrust(IntPtr.Zero, GenericVerifyV2, pData);
                }
                finally
                {
                    if (pData != IntPtr.Zero) Marshal.FreeHGlobal(pData);
                    Marshal.DestroyStructure(pFile, typeof(WINTRUST_FILE_INFO));
                    Marshal.FreeHGlobal(pFile);
                }
            }
        }
    }
}
