// BulkRefreshProcess.cs in GLSense.Addin.Core
// Ported from GLSense\Drilldowns\BulkRefreshProcess.cs (FinalWorkingCode). This is the
// actual bulk balance-refresh/snapshot engine that BalanceRefresh.RefreshBalancesInternalAsync
// delegates to via BulkRefreshProcess.StartRefreshing(...). Group F (discovered as a
// transitive dependency of BalanceRefresh.cs while porting it - see BalanceRefresh.cs's
// own header comment).
//
// Re-pointed vs. the original (business logic/REST URL/payload shape/response handling/
// STA-thread-marshaling/isolated-Excel-instance snapshot logic all unchanged):
//   - GLSense.Utilities/.Views -> GLSense.Addin.Core.Utilities/.Views.
//   - LogUtility.* (static) -> ServiceLocator.Logger?.*.
//   - AppPaths.TempFilesPath -> ServiceLocator.Paths.Temp (this project's IPathProvider).
//   - _state.ExcelApp (AppState.Instance.ExcelApp in the original) -> ServiceLocator.
//     ExcelApp (this project's AppState has no ExcelApp field - same re-pointing rule
//     DD_BL.cs/DD_JL.cs/BalanceRefresh.cs all use).
//   - GLSense.Utilities.BatchCalcScope -> GLSense.Addin.Core.Utilities.BatchCalcScope
//     (ported alongside this file in the same Group F pass).
//   - ExcelFormulaGenerator/DataTableBuilder/BalanceNormalizer - ported alongside this
//     file in the same Group F pass (same GLSense.Addin.Core.Drilldowns namespace, no
//     using-directive change needed).
//   - StrictCertificateValidator - already ported into this project's Helpers namespace
//     (used unchanged here).
using GLSense.Addin.Core.Helpers;
using GLSense.Addin.Core.Infrastructure;
using GLSense.Addin.Core.Utilities;
using GLSense.Addin.Core.Views;
using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Runtime.InteropServices;
using System.Text.Json.Nodes;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using Excel = Microsoft.Office.Interop.Excel;

namespace GLSense.Addin.Core.Drilldowns
{
#nullable enable
    public partial class BulkRefreshProcess
    {
        private readonly GLWaitWindow _win;
        private readonly AppState _state;
        private readonly SynchronizationContext? _excelContext;
        private readonly CancellationToken _token;

        private Exception? _procException;
        private bool _userCancelled;

        private Excel.Application? _excelApp;
        private Excel.Workbook? _workbook;
        private Excel.Worksheet? _worksheet;

        private JsonArray? _snapshotJsonArray;

        private readonly string _loginUrl;
        private readonly string _authToken;
        private readonly string _tempFilesPath;
        private readonly string _refreshFileName;
        private readonly string _refreshZipFileName;
        private readonly string _refreshJsonFileName;

        private string _refreshFilePath => Path.Combine(_tempFilesPath, _refreshFileName);
        private string _zipPath;
        private string _jsonPath;
        private string TempFilesRootWithSeparator => _tempFilesPath + Path.DirectorySeparatorChar;

        private readonly bool _isTypeSheet;
        private readonly bool _isSnapshot;
        private readonly string _snapShotFilepath;
        private string? _worksheetName;

        private BulkRefreshProcess(
            GLWaitWindow window,
            string? refreshMode,
            bool isSnapshot,
            string filepath,
            CancellationToken token,
            AppState? state = null,
            SynchronizationContext? excelContext = null)
        {
            _win = window;
            _token = token;
            _state = state ?? AppState.Instance;
            _excelContext = excelContext ?? SynchronizationContext.Current;

            _loginUrl = _state.LoginUrl;
            _authToken = _state.LoginToken;
            _tempFilesPath = ServiceLocator.Paths.Temp;
            _refreshFileName = AppConstants.RefreshFileName;
            _refreshZipFileName = AppConstants.RefreshZipFileName;
            _refreshJsonFileName = AppConstants.RefreshJsonFileName;

            _zipPath = Path.Combine(_tempFilesPath, _refreshZipFileName);
            _jsonPath = Path.Combine(_tempFilesPath, _refreshJsonFileName);

            _isSnapshot = isSnapshot;
            _snapShotFilepath = filepath;
            _isTypeSheet = string.Equals(refreshMode, "Sheet", StringComparison.OrdinalIgnoreCase);
        }

        public static Task<Exception?> StartRefreshing(
                GLWaitWindow window,
                string? refreshMode,
                bool isSnapshot,
                string filepath,
                CancellationToken token,
                AppState? state = null,
                SynchronizationContext? excelContext = null)
        {
            return new BulkRefreshProcess(window, refreshMode, isSnapshot, filepath, token, state, excelContext)
                .StartAsync();
        }

        private async Task<Exception?> StartAsync()
        {
            LogDebug($"BulkRefreshProcess.StartAsync started. isTypeSheet={_isTypeSheet}, isSnapshot={_isSnapshot}, snapshotFilePath={_snapShotFilepath}");

            _userCancelled = false;
            _snapshotJsonArray = null;
            await InitializeExcelReferencesAsync();

            try
            {
                Exception? ex;

                // RefreshPerf: per-step timings (debug log) - grep the log for "RefreshPerf".
                if (_isSnapshot)
                {
                    // The snapshot file is a plain copy of the workbook; balances come from the JSON path below and are
                    // written into the copy in step 5. Nothing is uploaded (the old path zipped + uploaded this file).
                    using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: snapshot S1 save copy"))
                        ex = await Step_SaveSnapshotCopy(_token);
                    if (ex != null) return HandleStepFailure(ex);
                }

                // Sheet/Book Refresh and Snapshot: JSON (one request per worksheet) replaces the old file steps 1-4.
                using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: JSON steps 1-4"))
                    ex = await Step_JsonBalances(_token);
                if (ex != null) { DeleteFailedSnapshotCopy(); return HandleStepFailure(ex); }

                using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: step 5 write balances back (recalculate)"))
                    ex = await Step_FinalRefresh(_token);
                if (ex != null) { DeleteFailedSnapshotCopy(); return HandleStepFailure(ex); }

                if (!_isSnapshot && _state.DebugLogs) // re-reads every value: only when debug logs are on
                {
                    await MessageProgressWindowAsync("Verifying refreshed values (debug logs on).");
                    await LogRefreshParityAsync();
                }

                _state.SnapshotSuccess = true;
                return null;
            }
            catch (Exception ex)
            {
                LogError(ex);
                DeleteFailedSnapshotCopy();
                return ex;
            }
        }

        // The snapshot copy is saved first and turned into values last: if a step in between fails (e.g. the server
        // rejects one sheet's balances) the copy still has live GLSense formulas under the user's snapshot name. Remove it.
        private void DeleteFailedSnapshotCopy()
        {
            if (!_isSnapshot || string.IsNullOrEmpty(_snapShotFilepath)) return;
            try
            {
                if (File.Exists(_snapShotFilepath))
                {
                    File.Delete(_snapShotFilepath);
                    LogWarn($"Snapshot failed - removed the unfinished copy '{_snapShotFilepath}'.");
                }
            }
            catch (Exception ex)
            {
                LogWarn($"Snapshot failed - could not remove the unfinished copy '{_snapShotFilepath}': {ex.Message}");
            }
        }

        private async Task InitializeExcelReferencesAsync()
        {
            await RunExcelAsync(() =>
            {
                _excelApp = ServiceLocator.ExcelApp;
                _workbook = _excelApp?.ActiveWorkbook;
                _worksheet = _excelApp?.ActiveSheet as Excel.Worksheet;
                _worksheetName = _worksheet?.Name; // read here: the snapshot's isolated thread must not call into this Excel
            });
        }

        private async Task<Exception?> Step_SaveAndZipWorkbook(CancellationToken token)
        {
            if (_workbook == null)
            {
                var ex = new Exception("No active workbook found.");
                LogError(ex);
                return ex;
            }

            return await RunLongRunningTask(token, ct => SaveAndZipWorkbookAsync(_workbook!, ct));
        }

        private async Task<Exception?> Step_SaveSnapshotCopy(CancellationToken token)
        {
            if (_workbook == null)
            {
                var ex = new Exception("No active workbook found.");
                LogError(ex);
                return ex;
            }

            try
            {
                token.ThrowIfCancellationRequested();
                await MessageProgressWindowAsync("Saving a copy of the workbook for the snapshot.");
                // Straight to the snapshot file (was: SaveCopyAs to Temp, then File.Copy). Includes unsaved changes.
                await RunExcelAsync(() =>
                {
                    _workbook!.CheckCompatibility = false;
                    _workbook.SaveCopyAs(_snapShotFilepath);
                });
                LogDebug($"RefreshPerf: snapshot copy size = {FileSizeText(_snapShotFilepath)} ({_snapShotFilepath})");
                return null;
            }
            catch (OperationCanceledException ex)
            {
                LogWarn("Snapshot canceled by user.");
                return ex;
            }
            catch (Exception ex)
            {
                LogError(ex);
                return ex;
            }
        }

        private async Task<Exception?> Step_UploadZipToServer(CancellationToken token)
        {
            string postUrl = await BuildUploadUrlAsync();

            try
            {
                await MessageProgressWindowAsync("File prepared for upload.");
                await UploadZiptoServerAsync(postUrl, token).ConfigureAwait(false);
                return null;
            }
            catch (OperationCanceledException ex)
            {
                LogWarn("Upload canceled by user.");
                return ex;
            }
            catch (Exception ex)
            {
                LogError(ex);
                return token.IsCancellationRequested ? null : ex;
            }
        }

        private async Task<string> BuildUploadUrlAsync()
        {
            if (_worksheet == null)
                return string.Empty;

            return await RunExcelAsync(() =>
            {
                long cubeId = _state.SelectedCube.CubeId;
                long coaId = _state.SelectedLedger.CoaId;

                if (_isTypeSheet)
                {
                    string sheetName = WebUtility.UrlEncode(_worksheet.Name);
                    return $"{_loginUrl}/rest/secure/finance/sheet-balances?cubeId={cubeId}&coaid={coaId}&sheetName={sheetName}";
                }

                return $"{_loginUrl}/rest/secure/finance/sheet-balances?cubeId={cubeId}&coaid={coaId}";
            });
        }

        private async Task<Exception?> Step_ExtractZipFile(CancellationToken token)
        {
            return await RunLongRunningTask(token, ct => ExtractZipFileAsync(ct));
        }

        private Task<Exception?> Step_BalancesToDataTable(CancellationToken token)
        {
            return RunLongRunningTask(token, ct => BalancestoDTAsync(ct));
        }

        private async Task<Exception?> Step_FinalRefresh(CancellationToken token)
        {
            if (_workbook == null || _worksheet == null)
            {
                var ex = new Exception("No active workbook or worksheet found.");
                LogError(ex);
                return ex;
            }

            if (_isSnapshot)
            {
                // Written straight into the saved copy's package - no second Excel (CLAUDE.md 122/123).
                // Only the GLSense cells change; nothing is recalculated (user, 17-Nov).
                await MessageProgressWindowAsync(_isTypeSheet
                    ? "Creating the sheet snapshot (balances to values, other sheets removed)."
                    : "Creating the workbook snapshot (balances to values).");
                return await RunLongRunningTask(token, ct =>
                {
                    SnapshotOpenXml.Result result;
                    using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 5 snapshot write (OpenXML)"))
                        result = SnapshotOpenXml.Apply(_snapShotFilepath,
                            _snapshotBalances ?? new Dictionary<string, Dictionary<(int row, int col), List<string>?>>(),
                            _isTypeSheet ? _worksheetName : null, ct);
                    LogDebug($"RefreshPerf: snapshot OpenXML: {result}; kept sheets: {string.Join(", ", result.KeptSheets)}" +
                             (result.DeletedSheets.Count > 0 ? $"; deleted: {string.Join(", ", result.DeletedSheets)}" : string.Empty));
                    if (_isTypeSheet && result.KeptSheets.Count > 1)
                        LogDebug($"Sheet snapshot of '{_worksheetName}' also kept {result.KeptSheets.Count - 1} sheet(s) it refers to: {string.Join(", ", result.KeptSheets.Where(s => !s.Equals(_worksheetName, StringComparison.OrdinalIgnoreCase)))}.");
                    return Task.CompletedTask;
                });
            }

            return await RunLongRunningTask(token, ct => RefreshWithBalancesAsync(_workbook!, _worksheet!, ct));
        }

        private static async Task<Exception?> RunLongRunningTask(
                CancellationToken token,
                Func<CancellationToken, Task> actionAsync)
        {
            try
            {
                await Task.Run(() => actionAsync(token), token).ConfigureAwait(false);
                return null;
            }
            catch (OperationCanceledException ex)
            {
                LogWarn($"{nameof(RunLongRunningTask)}|Operation canceled: {ex.Message}");
                return ex;
            }
            catch (Exception ex)
            {
                LogError(ex);
                return ex;
            }
        }

        private Exception? HandleStepFailure(Exception? ex)
        {
            _state.SnapshotSuccess = false;
            return ex;
        }

        private async Task SaveAndZipWorkbookAsync(Excel.Workbook wb, CancellationToken token)
        {
            LogDebug($"Saving and zipping the workbook \"{wb?.Name}\" started.");
            token.ThrowIfCancellationRequested();

            string filePath = _refreshFilePath;
            string zipPath = _zipPath;

            if (wb == null)
            {
                var ex = new Exception("No active workbook found for saving.");
                LogError(ex);
                throw ex;
            }

            try
            {
                await MessageProgressWindowAsync("Preparing for bulk refresh.");

                // Run SaveCopyAs on the Excel STA thread to avoid COM marshaling issues and UI flicker
                await RunExcelAsync(() =>
                {
                    wb.CheckCompatibility = false;
                    using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 1a Excel SaveCopyAs"))
                        wb.SaveCopyAs(filePath);
                });
                LogDebug($"RefreshPerf: saved copy size = {FileSizeText(filePath)} ({filePath})");

                if (_isSnapshot)
                {
                    try
                    {
                        if (File.Exists(filePath))
                        {
                            File.Copy(
                                filePath,
                                _snapShotFilepath,
                                overwrite: true);
                        }
                    }
                    catch (Exception ex)
                    {
                        LogError(ex);
                    }
                }

                token.ThrowIfCancellationRequested();

                await MessageProgressWindowAsync("Zipping the file.");
                await Task.Run(() =>
                {
                    token.ThrowIfCancellationRequested();

                    bool deleted = TryDeleteFileWithRetries(zipPath, token);
                    if (!deleted)
                    {
                        string altZip = Path.Combine(
                            _tempFilesPath,
                            $"{Path.GetFileNameWithoutExtension(_refreshZipFileName)}_{Guid.NewGuid():N}.zip");
                        LogWarn($"Could not delete '{zipPath}' after retries. Using alternate zip path '{altZip}'.");
                        _zipPath = altZip;
                        zipPath = altZip;
                    }

                    token.ThrowIfCancellationRequested();

                    using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 1b zip the copy"))
                    using (ZipArchive newfile = ZipFile.Open(zipPath, ZipArchiveMode.Create))
                        newfile.CreateEntryFromFile(filePath, _refreshFileName);
                }, token).ConfigureAwait(false);
                LogDebug($"RefreshPerf: upload zip size = {FileSizeText(zipPath)}");

                token.ThrowIfCancellationRequested();

                LogDebug($"Saving and zipping the workbook \"{wb?.Name}\" completed.");
            }
            catch (OperationCanceledException)
            {
                LogDebug("Save & ZIP canceled.");
                throw;
            }
            catch (Exception ex)
            {
                _procException = new Exception("Error during saving and zipping a copy of workbook.", ex);
                throw _procException;
            }
        }

        private bool TryDeleteFileWithRetries(string path, CancellationToken token, int maxAttempts = 3, int delayMs = 200)
        {
            for (int attempt = 1; attempt <= maxAttempts; attempt++)
            {
                token.ThrowIfCancellationRequested();

                try
                {
                    if (File.Exists(path))
                        File.Delete(path);

                    return true;
                }
                catch (IOException ex) when (attempt < maxAttempts)
                {
                    LogWarn($"Could not delete '{path}' (attempt {attempt}/{maxAttempts}): {ex.Message}");
                    Thread.Sleep(delayMs);
                }
            }

            try
            {
                token.ThrowIfCancellationRequested();
                if (File.Exists(path))
                    File.Delete(path);

                return true;
            }
            catch (IOException ex)
            {
                LogWarn($"Final delete attempt failed for '{path}': {ex.Message}");
                return false;
            }
        }

        private async Task UploadZiptoServerAsync(string? uri, CancellationToken token)

        {
            await MessageProgressWindowAsync("Uploading zip file to server.");

            var handler = new HttpClientHandler
            {
                SslProtocols = System.Security.Authentication.SslProtocols.Tls12 |
                               System.Security.Authentication.SslProtocols.Tls13,
                ServerCertificateCustomValidationCallback = StrictCertificateValidator.Validate
            };

            LogDebug($"Uploading file to the server. URL: {uri}");

            if (token.IsCancellationRequested) return;

            HandleCancellation(token);

            if (token.IsCancellationRequested) return;

            try
            {
                await MessageProgressWindowAsync("Creating HTTP client.");

                using var client = new HttpClient(handler);
                client.DefaultRequestHeaders.ExpectContinue = false;
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", _authToken);
                client.Timeout = Timeout.InfiniteTimeSpan;

                using var fileStream = new FileStream(_zipPath, FileMode.Open, FileAccess.Read);
                using var content = new StreamContent(fileStream);
                content.Headers.ContentType = new MediaTypeHeaderValue("application/zip");

                LogDebug($"Waiting for the server response. URL: {uri}");

                await MessageProgressWindowAsync("Uploading the workbook and waiting for the server..."); // OISR-23022

                HttpResponseMessage response;
                // The wait in the log too: "Still waiting for the server" every 30 s, then the timing line.
                using var wait = new ApiHelper.ServerWait("workbook refresh (sheet balances)", $"{uri}");
                // Covers sending the zip and the server's whole processing, up to the response headers.
                using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 2a upload + server processing (until response headers)"))
                    response = await client.PostAsync(uri, content, token);
                wait.ResponseStarted(response.StatusCode);

                await MessageProgressWindowAsync($"Received response from server. Status code: {response.StatusCode}");

                if (response.IsSuccessStatusCode)
                {

                    await MessageProgressWindowAsync("Upload successful, processing response stream.");

                    LogDebug("Upload completed successfully.");
                    LogDebug("Waiting for the response stream.");

                    using var responseStream = await response.Content.ReadAsStreamAsync();
                    using var fileOutput = new FileStream(_zipPath, FileMode.Create, FileAccess.Write);

                    byte[] buffer = new byte[16384];
                    int bytesRead;
                    LogDebug("Writing response stream to file.");

                    await MessageProgressWindowAsync("Saving server response to file.");
                    long responseBytes = 0;
                    using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 2b download response body"))
                    {
                        do
                        {
                            bytesRead = await responseStream.ReadAsync(buffer, 0, buffer.Length, token);
                            if (bytesRead > 0)
                            {
                                await fileOutput.WriteAsync(buffer, 0, bytesRead, token);
                                responseBytes += bytesRead;
                            }
                        } while (bytesRead != 0);
                    }
                    LogDebug($"RefreshPerf: response zip size = {responseBytes / 1024.0:F1} KB");
                    wait.Completed(response.StatusCode, responseBytes);

                    await MessageProgressWindowAsync("Response flushed to file.");

                    LogDebug("Response stream flushed to file.");
                }
                else
                {
                    var responseText = await response.Content.ReadAsStringAsync();
                    ServiceLocator.Logger?.LogDebug($"Upload failed: {response.StatusCode}");
                    _procException = new Exception(responseText);
                    throw _procException;
                }
            }
            catch (TaskCanceledException ex)
            {
                if (token.IsCancellationRequested)
                {
                    _procException = new Exception("Operation was canceled by the user.", ex);
                }
                else
                {
                    _procException = new Exception("Upload request timed out.", ex);
                }
                throw _procException;
            }
            catch (Exception ex)
            {
                // Log the exception for debugging but don't log as error if it will be caught upstream
                ServiceLocator.Logger?.LogDebug($"Upload exception (will be handled upstream): {ex.Message}");
                throw; // Just rethrow - the caller will handle logging
            }
        }

        private async Task ExtractZipFileAsync(CancellationToken token)
        {
            LogDebug("Zip file extraction started.");

            await MessageProgressWindowAsync("Extracting the response stream.");

            token.ThrowIfCancellationRequested();

            string errorString = GetModeErrorMessage();

            string zipPath = _zipPath;

            if (!File.Exists(zipPath))
                return;

            try
            {
                await MessageProgressWindowAsync("Opening zip file.");

                using ZipArchive archive = ZipFile.OpenRead(zipPath);
                foreach (ZipArchiveEntry entry in archive.Entries)
                {
                    token.ThrowIfCancellationRequested();

                    await ImprovedExtractToFileAsync(
                        entry,
                        TempFilesRootWithSeparator,
                        token,
                        Overwrite.Always
                    );
                }

                LogDebug("Zip file extraction completed.");
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (IOException exIO)
            {
                _procException = new Exception(errorString, exIO);
                throw _procException;
            }
            catch (Exception ex)
            {
                _procException = new Exception(errorString, ex);
                throw _procException;
            }
            finally
            {
                try
                {
                    if (File.Exists(zipPath))
                        File.Delete(zipPath);
                }
                catch (Exception cleanupEx)
                {
                    LogDebug($"Failed to delete zip after extraction: {cleanupEx.Message}");
                }
            }
        }

        private enum Overwrite
        {
            Always,
            IfNewer,
            Never
        }
        private async Task ImprovedExtractToFileAsync(
            ZipArchiveEntry entry,
            string? destinationRoot,
            CancellationToken token,
            Overwrite overwrite = Overwrite.Always)
        {
            try
            {
                token.ThrowIfCancellationRequested();
                await MessageProgressWindowAsync($"Extracting: {entry?.FullName ?? "(unknown)"}");

                if (entry == null)
                    throw new ArgumentNullException(nameof(entry));

                ValidateArgs(entry, destinationRoot);

                string destRoot = NormalizeRoot(destinationRoot!);
                string destPath = GetSafeDestinationPath(destRoot, entry);

                if (IsDirectoryEntry(entry))
                {
                    EnsureDirectory(destPath);
                    return;
                }

                EnsureDirectory(Path.GetDirectoryName(destPath)!);

                if (!ShouldExtract(entry, destPath, overwrite))
                    return;

                await CopyEntryToFileAsync(entry, destPath, overwrite, token).ConfigureAwait(false);

                File.SetLastWriteTimeUtc(destPath, entry.LastWriteTime.UtcDateTime);
            }
            catch (Exception ex)
            {
                _procException = new Exception("Error during extracting zip.", ex);
                throw _procException;
            }
        }


        private static void ValidateArgs(ZipArchiveEntry entry, string? destinationRoot)
        {
            if (entry is null)
                throw new ArgumentNullException(nameof(entry));
            if (string.IsNullOrWhiteSpace(destinationRoot))
                throw new ArgumentException("Destination path cannot be null or empty.", nameof(destinationRoot));
        }

        private static string NormalizeRoot(string destinationRoot)
        {
            return Path.GetFullPath(destinationRoot + Path.DirectorySeparatorChar);
        }

        private static string GetSafeDestinationPath(string destRoot, ZipArchiveEntry entry)
        {
            string relative = (entry.FullName ?? string.Empty).Replace('/', Path.DirectorySeparatorChar);
            string fullPath = Path.GetFullPath(Path.Combine(destRoot, relative));

            if (!fullPath.StartsWith(destRoot, StringComparison.OrdinalIgnoreCase))
                throw new IOException("Invalid entry path in archive (Zip Slip detected).");

            return fullPath;
        }

        private static bool IsDirectoryEntry(ZipArchiveEntry entry)
        {
            string name = entry.FullName ?? string.Empty;
            return name.EndsWith("/", StringComparison.Ordinal) || name.EndsWith("\\", StringComparison.Ordinal);
        }

        private static void EnsureDirectory(string path)
        {
            if (!Directory.Exists(path))
                Directory.CreateDirectory(path);
        }

        private static bool ShouldExtract(ZipArchiveEntry entry, string destinationFile, Overwrite overwrite)
        {
            switch (overwrite)
            {
                case Overwrite.Never:
                    return !File.Exists(destinationFile);

                case Overwrite.IfNewer:
                    if (!File.Exists(destinationFile)) return true;
                    DateTime srcUtc = entry.LastWriteTime.UtcDateTime;
                    DateTime dstUtc = File.GetLastWriteTimeUtc(destinationFile);
                    return srcUtc > dstUtc;

                case Overwrite.Always:
                default:
                    return true;
            }
        }

        private static async Task CopyEntryToFileAsync(
            ZipArchiveEntry entry,
            string destinationFile,
            Overwrite overwrite,
            CancellationToken token)
        {
            var mode = overwrite == Overwrite.Never ? FileMode.CreateNew : FileMode.Create;

            token.ThrowIfCancellationRequested();

            using (var source = entry.Open())
            using (var target = new FileStream(
                destinationFile,
                mode,
                FileAccess.Write,
                FileShare.None,
                bufferSize: 81920,
                useAsync: true))
            {
                await source.CopyToAsync(target, 81920, token).ConfigureAwait(false);
            }
        }


        private async Task BalancestoDTAsync(CancellationToken token)
        {
            LogDebug("Exporting balances to data table started.");

            token.ThrowIfCancellationRequested();

            await MessageProgressWindowAsync("Reading balances from json.");

            string jsonFileName = _jsonPath;

            try
            {
                if (File.Exists(jsonFileName))
                {
                    await Task.Run(() =>
                    {
                        token.ThrowIfCancellationRequested();

                        string jsonString;
                        using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 4a read response json file"))
                            jsonString = File.ReadAllText(jsonFileName);
                        _state.CalculatedBalances = new DataTable();
                        // OISR-22830 pattern: a large response is saved in full to the Temp folder and the log gets a
                        // preview + the file path (writing tens of MB into the log skewed debug-mode timings).
                        if (_state.DebugLogs)
                        {
                            using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 4a2 save response to Temp (debug only)"))
                                LogDebug($"Server response data ({jsonString.Length:N0} chars): {GLSense.Shared.LargeLogText.ToLogText(jsonString, ServiceLocator.Paths?.Temp, "sheet-balances_response")}");
                        }

                        if (!string.IsNullOrWhiteSpace(jsonString) &&
                            jsonString.IndexOf("balanceValue", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            jsonString = jsonString.Replace("=@_XLL.", "=_XLL");

                            JsonArray? rawJson;
                            using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 4b parse response json"))
                                rawJson = JsonNode.Parse(jsonString)?.AsArray();
                            LogDebug($"RefreshPerf: response records = {rawJson?.Count ?? 0:N0}");

                            if (rawJson != null)
                            {
                                if (_isSnapshot)
                                {
                                    _snapshotJsonArray = ExcelFormulaGenerator.GenerateExcelOutput(rawJson);
                                }
                                else
                                {
                                    JsonArray normalized;
                                    using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 4c normalize balances"))
                                        normalized = BalanceNormalizer.Normalize(rawJson);
                                    using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 4d build DataTable"))
                                        _state.CalculatedBalances = DataTableBuilder.ToDataTable(normalized);
                                    LogDebug($"RefreshPerf: DataTable rows = {_state.CalculatedBalances?.Rows.Count ?? 0:N0}, adaptive-memory hits = {_state.CalculatedBalances?.AsEnumerable().Count(r => r["cache"] is bool hit && hit) ?? 0:N0}");

                                    if (_state.CalculatedBalances != null && _state.CalculatedBalances.Rows.Count > 0)
                                    {
                                        PrepareBatchCache();
                                    }
                                }
                            }
                            else
                            {
                                ServiceLocator.Logger?.LogWarn("Unable to parse balance data JSON.");
                            }
                        }
                        else
                        {
                            ServiceLocator.Logger?.LogWarn("No balance data found in the server response.");
                        }
                    }, token).ConfigureAwait(false);
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                _procException = new Exception("Exception in exporting balances to data table.", ex);
                throw _procException;
            }
            finally
            {
                try
                {
                    if (File.Exists(jsonFileName))
                        File.Delete(jsonFileName);
                }
                catch (Exception cleanupEx)
                {
                    LogDebug($"Failed to delete JSON file: {cleanupEx.Message}");
                }
            }
        }
        private readonly object _preComputedLock = new object();
        private void PrepareBatchCache()
        {
            lock (_preComputedLock)
            {
                LogDebug("Preparing batch cache for balances.");
                Stopwatch stopwatch = Stopwatch.StartNew();
                _state.PreComputedBalances = new Dictionary<string, object>();
                foreach (DataRow row in _state.CalculatedBalances.Rows)
                {
                    string key = row["formulaKey"].ToString();

                    if (string.IsNullOrWhiteSpace(key))
                        continue;

                    object balanceValueObject = row["balanceValue"];

                    _state.PreComputedBalances[key] = GetResultValue(balanceValueObject);
                }
                stopwatch.Stop();
                LogDebug($"Batch cache preparation completed in {stopwatch.ElapsedMilliseconds} ms. Cache size: {_state.PreComputedBalances.Count}");
            }
        }
        private static object GetResultValue(object obj)
        {
            try
            {
                if (obj == null || string.IsNullOrEmpty(obj.ToString()))
                    return obj ?? "#Null Exception";

                // Handle Excel double directly (most common case)
                if (obj is double d)
                {
                    return d;
                }

                // Parse string values (handles "40645271.100")
                if (double.TryParse(obj.ToString().Trim(), NumberStyles.Any, CultureInfo.InvariantCulture, out double numericValue))
                {
                    return numericValue;
                }

                return obj; // Non-numeric strings, dates, etc.
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, $"GetResultValue|{obj}");
                return obj;
            }
        }
        private async Task RefreshWithBalancesAsync(
            Excel.Workbook wrkbook,
            Excel.Worksheet wrksheet,
            CancellationToken token)
        {
            await MessageProgressWindowAsync("Refreshing balance formulas.");
            LogDebug("Refreshing the formulas started.");

            token.ThrowIfCancellationRequested();
            if (IsCancelled(token)) return;

            try
            {
                if (_isTypeSheet)
                {
                    await RefreshSheetAsync(wrksheet, token);
                }
                else
                {
                    await RefreshWorkbookAsync(wrkbook, token);
                    await ReactivateOriginalSheet(wrkbook);
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                _procException = new Exception("Error during formula refresh.", ex);
                throw _procException;
            }
            finally
            {
                LogDebug("Refreshing the formulas completed.");
            }
        }

        private async Task RefreshSheetAsync(
            Excel.Worksheet sheet,
            CancellationToken token = default)
        {
            if (sheet == null) return;

            token.ThrowIfCancellationRequested();

            // Read on Excel's thread: this method runs on a ThreadPool thread (CLAUDE.md 95).
            string sheetName = await RunExcelAsync(() => sheet.Name);
            await MessageProgressWindowAsync(
                $"Refreshing worksheet \"{sheetName}\".");

            await RunExcelAsync(() =>
            {
                using (new BatchCalcScope())
                {
                    Excel.Range? formulaCells = null;
                    Stopwatch stopwatch = new Stopwatch();
                    try
                    {
                        try
                        {

                            LogDebug($"Finding formula cells in sheet \"{sheet.Name}\".");
                            stopwatch.Start();
                            formulaCells = sheet.Cells.SpecialCells(
                                Excel.XlCellType.xlCellTypeFormulas);
                            stopwatch.Stop();
                            LogDebug($"Finding formula cells completed in {stopwatch.ElapsedMilliseconds} ms.");
                        }
                        catch (Exception ex)
                        {
                            ServiceLocator.Logger?.LogWarn($"RefreshSheetAsync: failed to find formula cells (non-fatal): {ex.Message}");
                            return;
                        }

                        if (formulaCells != null)
                        {
                            LogDebug($"Accessing Areas of the formula cells range in sheet \"{formulaCells.Worksheet.Name}\".");
                            stopwatch.Start();
                            var areas = formulaCells.Areas;
                            stopwatch.Stop();
                            LogDebug($"Accessing Areas completed in {stopwatch.ElapsedMilliseconds} ms. Area count: {areas.Count}");

                            LogDebug($"Iterating through Areas to build MasterRange for sheet \"{formulaCells.Worksheet.Name}\".");
                            stopwatch.Restart();

                            for (int i = 1; i <= areas.Count; i++)
                            {
                                LogDebug($"Processing Area {i}/{areas.Count} in sheet \"{formulaCells.Worksheet.Name}\".");
                                Excel.Range? area = areas[i];
                                try
                                {
                                    LogDebug($"Accessing Area {i} range in sheet \"{formulaCells.Worksheet.Name}\".");
                                    stopwatch.Restart();
                                    var areaRange = area; // Access the range to ensure it's valid
                                    area = null; // Release the original area reference immediately to reduce COM object count
                                    stopwatch.Stop();
                                    LogDebug($"Accessing Area {i} completed in {stopwatch.ElapsedMilliseconds} ms. Area address: {areaRange.Address}");

                                    LogDebug($"Marking Area Dirty for Calculation in sheet \"{formulaCells.Worksheet.Name}\".");
                                    stopwatch.Restart();
                                    areaRange.Dirty();
                                    stopwatch.Stop();
                                    LogDebug($"Marking Area {i} Dirty completed in {stopwatch.ElapsedMilliseconds} ms.");

                                    LogDebug($"Calculating Area {i} in sheet \"{formulaCells.Worksheet.Name}\".");
                                    stopwatch.Restart();
                                    areaRange.Calculate();
                                    stopwatch.Stop();
                                    LogDebug($"Calculating Area {i} completed in {stopwatch.ElapsedMilliseconds} ms.");
                                }
                                finally
                                {
                                    // Release each area after use
                                    if (area != null)
                                        Marshal.ReleaseComObject(area);
                                }

                            }
                        }
                    }
                    finally
                    {
                        if (formulaCells != null)
                            Marshal.ReleaseComObject(formulaCells);
                    }
                }
            });
        }

        private async Task RefreshWorkbookAsync(
                Excel.Workbook workbook,
                CancellationToken token = default)
        {
            if (workbook == null) return;

            token.ThrowIfCancellationRequested();

            await MessageProgressWindowAsync("Refreshing entire workbook.");

            await RunExcelAsync(() =>
            {
                using (new BatchCalcScope())
                {
                    foreach (Excel.Worksheet sheet in workbook.Worksheets)
                    {
                        token.ThrowIfCancellationRequested();
                        MessageProgressWindowAsync($"Refreshing worksheet \"{sheet.Name}\".");
                        Excel.Range? formulaCells = null;

                        try
                        {

                            try
                            {
                                // Use the entire sheet's cells when searching for formulas. UsedRange
                                // can sometimes exclude cells with formulas, so search sheet.Cells
                                // to ensure we find all formula cells.
                                using (PerformanceHelper.MeasureExecutionTime($"RefreshPerf: 5a [{sheet.Name}] find formula cells"))
                                    formulaCells = sheet.Cells.SpecialCells(
                                        Excel.XlCellType.xlCellTypeFormulas);
                            }
                            catch (Exception ex)
                            {
                                ServiceLocator.Logger?.LogWarn($"RefreshWorkbookAsync: failed to get formula cells on sheet '{sheet?.Name}' (non-fatal): {ex.Message}");
                                continue;
                            }

                            if (formulaCells != null)
                            {
                                LogDebug($"RefreshPerf: [{sheet.Name}] formula cells = {formulaCells.CountLarge:N0}, areas = {formulaCells.Areas.Count:N0}");
                                using (PerformanceHelper.MeasureExecutionTime($"RefreshPerf: 5b [{sheet.Name}] Dirty"))
                                    formulaCells.Dirty();
                                using (PerformanceHelper.MeasureExecutionTime($"RefreshPerf: 5c [{sheet.Name}] Calculate"))
                                    formulaCells.Calculate();
                            }
                        }
                        finally
                        {
                            if (formulaCells != null)
                                Marshal.ReleaseComObject(formulaCells);

                            Marshal.ReleaseComObject(sheet);
                        }
                    }

                    using (PerformanceHelper.MeasureExecutionTime("RefreshPerf: 5d Application.Calculate"))
                        workbook.Application.Calculate();
                }
            });
        }

        private static string FileSizeText(string path)
        {
            try { return File.Exists(path) ? $"{new FileInfo(path).Length / (1024.0 * 1024.0):F2} MB" : "(missing)"; }
            catch (IOException) { return "(unknown)"; }
        }

        private async Task ReactivateOriginalSheet(Excel.Workbook wrkbook)
        {
            if (_worksheet == null) return;

            await RunExcelAsync(() =>
            {
                try
                {
                    // Read on Excel's thread: this method runs on a ThreadPool thread (CLAUDE.md 95).
                    string? originalSheetName = _worksheet.Name;
                    if (string.IsNullOrWhiteSpace(originalSheetName)) return;
                    var originalSheet = (Excel.Worksheet)wrkbook.Worksheets[originalSheetName];
                    originalSheet?.Activate();
                }
                catch (Exception ex)
                {
                    LogError(ex);
                }
            });
        }

        private bool IsCancelled(CancellationToken token)
        {
            HandleCancellation(token);
            return token.IsCancellationRequested;
        }

        private void HandleCancellation(CancellationToken token)
        {
            if (token.IsCancellationRequested && !_userCancelled)
            {
                _userCancelled = true;
                try
                {
                    token.ThrowIfCancellationRequested();
                }
                catch (OperationCanceledException ex)
                {
                    LogWarn($"HandleCancellation detected operation canceled: {ex.Message}");
                }
                catch (Exception ex)
                {
                    LogWarn($"Unexpected error in HandleCancellation: {ex.Message}");
                }
            }
        }
        private Task MessageProgressWindowAsync(string? message)
        {
            if (_win == null || _win.Dispatcher == null || _win.Dispatcher.HasShutdownStarted)
                return Task.CompletedTask;

            try
            {
                // Fire-and-forget: the window has its own UI thread (BalanceRefresh.CreateAndShowProgressWindow), so
                // nothing needs to wait for the label, and a window closed by Cancel must not fail the refresh.
                _ = _win.Dispatcher.InvokeAsync(
                    () =>
                    {
                        _win.SetProcessMessage(message);
                    },
                    DispatcherPriority.Normal);

                return Task.CompletedTask;
            }
            catch (TaskCanceledException)
            {
                ServiceLocator.Logger?.LogDebug("BulkRefreshProcess.MessageProgressWindowAsync: dispatcher invoke was cancelled (window likely closing).");
                return Task.CompletedTask;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "BulkRefreshProcess.MessageProgressWindowAsync");
                return Task.CompletedTask;
            }
        }

        private string GetModeErrorMessage()
        {
            if (_isSnapshot)
            {
                return "An internal error occurred while creating the snapshot.";
            }

            return _isTypeSheet
                ? "An internal error occurred while performing the sheet refresh."
                : "An internal error occurred while performing the book refresh.";
        }

        private static class ExcelStaDispatcher
        {
            public static Task Run(SynchronizationContext? context, Action action)
            {
                if (context == null || context == SynchronizationContext.Current)
                {
                    action();
                    return Task.CompletedTask;
                }

                var tcs = new TaskCompletionSource<object?>();
                context.Post(_ =>
                {
                    try
                    {
                        action();
                        tcs.SetResult(null);
                    }
                    catch (Exception ex)
                    {
                        tcs.SetException(ex);
                    }
                }, null);
                return tcs.Task;
            }

            public static Task<T> Run<T>(SynchronizationContext? context, Func<T> func)
            {
                if (context == null || context == SynchronizationContext.Current)
                {
                    return Task.FromResult(func());
                }

                var tcs = new TaskCompletionSource<T>();
                context.Post(_ =>
                {
                    try
                    {
                        T result = func();
                        tcs.SetResult(result);
                    }
                    catch (Exception ex)
                    {
                        tcs.SetException(ex);
                    }
                }, null);
                return tcs.Task;
            }
        }

        private Task RunExcelAsync(Action action) => ExcelStaDispatcher.Run(_excelContext, action);

        private Task<T> RunExcelAsync<T>(Func<T> func) => ExcelStaDispatcher.Run(_excelContext, func);

        private static void LogDebug(string? msg) => ServiceLocator.Logger?.LogDebug(msg);
        private static void LogWarn(string? msg) => ServiceLocator.Logger?.LogWarn(msg);
        private static void LogError(Exception ex, string? msg = null)
        {
            if (msg == null)
                ServiceLocator.Logger?.LogException(ex);
            else
                ServiceLocator.Logger?.LogError($"{msg} :: {ex}");
        }
    }
#nullable restore
}
