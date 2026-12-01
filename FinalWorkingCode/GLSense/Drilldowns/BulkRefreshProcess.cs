using GLSense.Utilities;
using GLSense.Views;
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

namespace GLSense.Drilldowns
{
#nullable enable
    public class BulkRefreshProcess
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
            _tempFilesPath = AppPaths.TempFilesPath;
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
            LogDebug($"BulkRefreshProcess.StartAsync started. IsSnapshot={_isSnapshot}, IsTypeSheet={_isTypeSheet}");
            _userCancelled = false;
            _snapshotJsonArray = null;
            await InitializeExcelReferencesAsync();

            try
            {
                Exception? ex;

                ex = await Step_SaveAndZipWorkbook(_token);
                if (ex != null) return HandleStepFailure(ex);

                ex = await Step_UploadZipToServer(_token);
                if (ex != null) return HandleStepFailure(ex);

                ex = await Step_ExtractZipFile(_token);
                if (ex != null) return HandleStepFailure(ex);

                ex = await Step_BalancesToDataTable(_token);
                if (ex != null) return HandleStepFailure(ex);

                ex = await Step_FinalRefresh(_token);
                if (ex != null) return HandleStepFailure(ex);

                _state.SnapshotSuccess = true;
                return null;
            }
            catch (Exception ex)
            {
                LogError(ex);
                return ex;
            }
        }

        private async Task InitializeExcelReferencesAsync()
        {
            await RunExcelAsync(() =>
            {
                _excelApp = _state.ExcelApp;
                _workbook = _excelApp?.ActiveWorkbook;
                _worksheet = _excelApp?.ActiveSheet as Excel.Worksheet;
            });

            LogDebug($"InitializeExcelReferencesAsync: workbook=\"{_workbook?.Name}\", worksheet=\"{_worksheet?.Name}\".");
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
                    string sheetUrl = $"{_loginUrl}{AppConstants.RestSecure}sheet-balances?cubeId={cubeId}&coaid={coaId}&sheetName={sheetName}";
                    LogDebug($"BuildUploadUrlAsync: built sheet upload URL: {sheetUrl}");
                    return sheetUrl;
                }

                string bookUrl = $"{_loginUrl}{AppConstants.RestSecure}sheet-balances?cubeId={cubeId}&coaid={coaId}";
                LogDebug($"BuildUploadUrlAsync: built book upload URL: {bookUrl}");
                return bookUrl;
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
                await MessageProgressWindowAsync("Creating snapshot...");
                return await RunSnapshotInIsolatedExcelAsync(
                    _snapShotFilepath,
                    async workbook =>
                    {
                        await UpdateCellsFromJsonFastAsync(workbook);
                        await RemoveGlSenseFormulasFastAsync(workbook);
                        await DeleteOtherSheetsIfWorksheetSnapshotAsync(workbook);
                    },
                    token);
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
                    wb.SaveCopyAs(filePath);
                });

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

                    using ZipArchive newfile = ZipFile.Open(zipPath, ZipArchiveMode.Create);
                    newfile.CreateEntryFromFile(filePath, _refreshFileName);
                }, token).ConfigureAwait(false);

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

                await MessageProgressWindowAsync("Sending upload request to server.");

                // OISR-23022: the wait in the log too - "Still waiting for the server" every 30 s, then the timing line.
                using var wait = new GLSense.Helpers.ApiHelper.ServerWait("workbook refresh (sheet balances)", $"{uri}");
                var response = await client.PostAsync(uri, content, token);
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
                    do
                    {
                        bytesRead = await responseStream.ReadAsync(buffer, 0, buffer.Length, token);
                        if (bytesRead > 0)
                        {
                            await fileOutput.WriteAsync(buffer, 0, bytesRead, token);
                        }
                    } while (bytesRead != 0);
                    wait.Completed(response.StatusCode, fileOutput.Length);

                    await MessageProgressWindowAsync("Response flushed to file.");

                    LogDebug("Response stream flushed to file.");
                }
                else
                {
                    var responseText = await response.Content.ReadAsStringAsync();
                    LogUtility.LogDebug($"Upload failed: {response.StatusCode}");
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
                LogUtility.LogDebug($"Upload exception (will be handled upstream): {ex.Message}");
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

                        string jsonString = File.ReadAllText(jsonFileName);
                        _state.CalculatedBalances = new System.Data.DataTable();
                        LogDebug($"Server response data : {jsonString}");

                        if (!string.IsNullOrWhiteSpace(jsonString) &&
                            jsonString.IndexOf("balanceValue", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            jsonString = jsonString.Replace("=@_XLL.", "=_XLL");

                            JsonArray? rawJson = JsonNode.Parse(jsonString)?.AsArray();

                            if (rawJson != null)
                            {
                                if (_isSnapshot)
                                {
                                    _snapshotJsonArray = ExcelFormulaGenerator.GenerateExcelOutput(rawJson);
                                }
                                else
                                {
                                    JsonArray normalized = BalanceNormalizer.Normalize(rawJson);
                                    _state.CalculatedBalances = DataTableBuilder.ToDataTable(normalized);

                                    if (_state.CalculatedBalances!=null && _state.CalculatedBalances.Rows.Count > 0)
                                    {
                                        PrepareBatchCache();
                                    }
                                }
                            }
                            else
                            {
                                LogUtility.LogWarn("Unable to parse balance data JSON.");
                            }
                        }
                        else
                        {
                            LogUtility.LogWarn("No balance data found in the server response.");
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
                LogUtility.LogException(ex, $"GetResultValue|{obj}");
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

            // R1: read on Excel's thread - this method can run on a ThreadPool thread.
            string sheetName = await RunExcelAsync(() => sheet.Name);
            await MessageProgressWindowAsync(
                $"Refreshing worksheet \"{sheetName}\".");

            await RunExcelAsync(() =>
            {
                using (new GLSense.Utilities.BatchCalcScope())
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
                            LogUtility.LogWarn($"RefreshSheetAsync: failed to find formula cells (non-fatal): {ex.Message}");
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
                using (new GLSense.Utilities.BatchCalcScope())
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
                                formulaCells = sheet.Cells.SpecialCells(
                                    Excel.XlCellType.xlCellTypeFormulas);
                            }
                            catch (Exception ex)
                            {
                                LogUtility.LogWarn($"RefreshWorkbookAsync: failed to get formula cells on sheet '{sheet?.Name}' (non-fatal): {ex.Message}");
                                continue;
                            }

                            if (formulaCells != null)
                            {
                                formulaCells.Dirty();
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

                    workbook.Application.Calculate();
                }
            });
        }

        private async Task ReactivateOriginalSheet(Excel.Workbook wrkbook)
        {
            if (_worksheet == null) return;

            await RunExcelAsync(() =>
            {
                try
                {
                    // R1: read on Excel's thread - this method can run on a ThreadPool thread.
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

        private Task<Exception?> RunSnapshotInIsolatedExcelAsync(
    string filePath,
    Func<Excel.Workbook, Task> processor,
    CancellationToken token)
        {
            var tcs = new TaskCompletionSource<Exception?>();

            var thread = new Thread(() =>
            {
                Excel.Application? app = null;
                Excel.Workbook? book = null;

                try
                {
                    token.ThrowIfCancellationRequested();

                    app = new Excel.Application
                    {
                        Visible = false,
                        ScreenUpdating = false,
                        EnableEvents = false,
                        DisplayAlerts = false
                    };

                    book = app.Workbooks.Open(filePath, ReadOnly: false);

                    app.Calculation = Excel.XlCalculation.xlCalculationManual;
                    app.AskToUpdateLinks = false;
                    app.AlertBeforeOverwriting = false;
                    app.CalculationInterruptKey = Excel.XlCalculationInterruptKey.xlNoKey;

                    token.ThrowIfCancellationRequested();

                    processor(book).GetAwaiter().GetResult();

                    token.ThrowIfCancellationRequested();

                    book.Save();
                    book.Close(false);
                    app.Quit();

                    tcs.SetResult(null);
                }
                catch (OperationCanceledException ex)
                {
                    LogWarn($"RunSnapshotInIsolatedExcelAsync: operation canceled: {ex.Message}");
                    tcs.SetResult(ex);
                }
                catch (Exception ex)
                {
                    LogUtility.LogException(ex, "RunSnapshotInIsolatedExcelAsync");
                    tcs.SetResult(ex);
                }
                finally
                {
                    try
                    {
                        book?.Close(false);
                    }
                    catch (Exception ex)
                    {
                        LogUtility.LogWarn($"RunSnapshotInIsolatedExcelAsync: failed to close workbook (non-fatal): {ex.Message}");
                    }

                    if (book != null)
                        Marshal.ReleaseComObject(book);

                    try
                    {
                        app?.Quit();
                    }
                    catch (Exception ex)
                    {
                        LogUtility.LogWarn($"RunSnapshotInIsolatedExcelAsync: failed to quit Excel app (non-fatal): {ex.Message}");
                    }

                    if (app != null)
                        Marshal.ReleaseComObject(app);

                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            });

            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();

            return tcs.Task;
        }

        private async Task UpdateCellsFromJsonFastAsync(Excel.Workbook workbook)
        {
            if (workbook == null)
            {
                LogUtility.LogWarn("UpdateCellsFromJsonFastAsync: workbook is null, aborting.");
                return;
            }

            await MessageProgressWindowAsync("Updating balances from json.");

            var grouped = _snapshotJsonArray
                ?.OfType<JsonObject>()
                .Where(x => x["excelSheet"] != null && x["excelCell"] != null)
                .GroupBy(x => x["excelSheet"]!.GetValue<string>())
                .ToList() ?? new();

            LogDebug($"UpdateCellsFromJsonFastAsync: updating cells across {grouped.Count} sheet group(s) in workbook \"{workbook?.Name}\".");

            // No Task.Yield() here: this method runs on the isolated STA thread
            // (see RunSnapshotInIsolatedExcelAsync), which has no SynchronizationContext
            // or message pump, so yielding would resume subsequent Excel COM calls on
            // an arbitrary ThreadPool thread — a cross-thread COM violation.
            foreach (var group in grouped)
            {
                if (string.IsNullOrWhiteSpace(group.Key))
                    continue;

                Excel.Worksheet sheet;

                try
                {
                    // workbook was already confirmed non-null at method entry above;
                    // null-forgiving here just satisfies flow analysis, which doesn't
                    // carry that narrowing across the earlier `await` and the `?.` uses
                    // in the debug log line.
                    if (workbook!.Worksheets == null)
                    {
                        LogUtility.LogWarn($"UpdateCellsFromJsonFastAsync: workbook.Worksheets is null; skipping sheet group '{group.Key}'.");
                        continue;
                    }

                    sheet = (Excel.Worksheet)workbook.Worksheets[group.Key];
                }
                catch (Exception ex)
                {
                    LogUtility.LogWarn($"UpdateCellsFromJsonFastAsync: worksheet '{group.Key}' not found in workbook (non-fatal): {ex.Message}");
                    continue;
                }

                foreach (var item in group)
                {
                    string address = item["excelCell"]!
                        .GetValue<string>()
                        .Replace("$", "");

                    Excel.Range cell = sheet.Range[address];

                    bool hasReferences =
                        item["hasReferences"]?.GetValue<bool>() ?? false;

                    if (hasReferences)
                        cell.Formula = item["formula"]?.GetValue<string>() ?? "";
                    else
                        cell.Value = item["value"]?.GetValue<string>();

                    Marshal.ReleaseComObject(cell);
                }

                Marshal.ReleaseComObject(sheet);
            }
        }
        private async Task RemoveGlSenseFormulasFastAsync(Excel.Workbook workbook)
        {
            if (workbook == null)
            {
                LogUtility.LogWarn("RemoveGlSenseFormulasFastAsync: workbook is null, aborting.");
                return;
            }

            await MessageProgressWindowAsync("Replacing glsense formulas with values.");
            LogDebug($"RemoveGlSenseFormulasFastAsync started for workbook \"{workbook?.Name}\".");

            // workbook was already confirmed non-null at method entry above;
            // null-forgiving here just satisfies flow analysis, which doesn't carry
            // that narrowing across the earlier `await` and the `?.` uses above.
            if (workbook!.Worksheets == null)
            {
                LogUtility.LogWarn($"RemoveGlSenseFormulasFastAsync: workbook.Worksheets is null; nothing to process for workbook \"{workbook?.Name}\".");
                return;
            }

            foreach (Excel.Worksheet sheet in workbook.Worksheets)
            {
                if (_isTypeSheet &&
                    sheet.Name != _worksheet?.Name)
                {
                    Marshal.ReleaseComObject(sheet);
                    continue;
                }

                Excel.Range formulaCells;

                try
                {
                    formulaCells = sheet.Cells.SpecialCells(
                        Excel.XlCellType.xlCellTypeFormulas);
                }
                catch (Exception ex)
                {
                    LogWarn($"RemoveGlSenseFormulasFastAsync: no formula cells found on sheet '{sheet?.Name}' (non-fatal): {ex.Message}");
                    Marshal.ReleaseComObject(sheet);
                    continue;
                }

                if (formulaCells == null)
                {
                    Marshal.ReleaseComObject(sheet);
                    continue;
                }

                // SpecialCells may return a non-contiguous range (multiple Areas).
                // Accessing .Formula on the union can return unexpected/partial results.
                // Iterate each Area and process it individually to ensure we handle
                // all formula cells on the sheet correctly.
                Excel.Range? area = null;
                try
                {
                    foreach (Excel.Range a in formulaCells.Areas)
                    {
                        area = a;

                        object? formulaObj = null;
                        object? valueObj = null;

                        try
                        {
                            formulaObj = area.Formula;
                            valueObj = area.Value2;
                        }
                        catch (Exception ex)
                        {
                            // Skip this area if we cannot read formulas/values
                            LogUtility.LogWarn($"RemoveGlSenseFormulasFastAsync: unable to read formulas/values for area (non-fatal): {ex.Message}");
                            Marshal.ReleaseComObject(area);
                            continue;
                        }

                        // Single-cell area (or uniform single formula) handling
                        if (!(formulaObj is object[,]))
                        {
                            string formula = formulaObj?.ToString() ?? string.Empty;

                            if (formula.IndexOf("GLSENSE", StringComparison.OrdinalIgnoreCase) >= 0 &&
                                formula.IndexOf("GETBALANCE", StringComparison.OrdinalIgnoreCase) < 0)
                            {
                                try { area.Value2 = ToTextValue(valueObj); }
                                catch (Exception ex)
                                {
                                    LogUtility.LogWarn($"RemoveGlSenseFormulasFastAsync: failed to set single-cell area value (non-fatal): {ex.Message}");
                                }
                            }

                            Marshal.ReleaseComObject(area);
                            continue;
                        }

                        var formulas = (object[,])formulaObj;
                        var values = (object[,])valueObj;

                        bool modified = false;

                        // NOTE: This method runs on a dedicated isolated STA thread (see
                        // RunSnapshotInIsolatedExcelAsync), which blocks synchronously via
                        // GetAwaiter().GetResult() and installs no SynchronizationContext.
                        // Wrapping this array math in Task.Run would resume the subsequent
                        // area.Value2 write / Marshal.ReleaseComObject(area) calls on an
                        // arbitrary ThreadPool thread — a cross-thread COM violation.
                        // The math itself is cheap (in-memory array manipulation), so it
                        // runs synchronously in-line on the STA thread instead.
                        int rows = formulas.GetLength(0);
                        int cols = formulas.GetLength(1);

                        for (int r = 1; r <= rows; r++)
                        {
                            for (int c = 1; c <= cols; c++)
                            {
                                if (formulas[r, c] is string formula &&
                                    formula.IndexOf("GLSENSE", StringComparison.OrdinalIgnoreCase) >= 0 &&
                                    formula.IndexOf("GETBALANCE", StringComparison.OrdinalIgnoreCase) < 0)
                                {
                                    formulas[r, c] = values[r, c];
                                    modified = true;
                                }
                            }
                        }

                        if (modified)
                        {
                            try { area.Value2 = ToTextArray(formulas); }
                            catch (Exception ex)
                            {
                                LogUtility.LogWarn($"RemoveGlSenseFormulasFastAsync: failed to set area values (non-fatal): {ex.Message}");
                            }
                        }

                        Marshal.ReleaseComObject(area);
                    }
                }
                    finally
                    {
                        // Ensure formulaCells is released
                        try { Marshal.ReleaseComObject(formulaCells); }
                        catch (Exception ex)
                        {
                            LogUtility.LogWarn($"RemoveGlSenseFormulasFastAsync: failed to release formulaCells COM object (non-fatal): {ex.Message}");
                        }
                        Marshal.ReleaseComObject(sheet);
                    }
            }
        }

        private static object? ToTextValue(object value)
        {
            if (value == null)
                return null;

            if (IsExcelErrorObject(value))
            {
                return "#GETTING_DATA";
            }

            var text = value.ToString() ?? string.Empty;
            if (text.Length > 0 && text[0] == '\'')
                return text;

            return "'" + text;
        }

        private static bool IsExcelErrorObject(object? value)
        {
            if (value == null) return false;

            // Common COM Excel error sentinel observed: -2146826246 (displays as #VALUE!)
            // Handle numeric boxed errors (int/long/double)
            try
            {
                if (value is int i && i == -2146826246) return true;
                if (value is long l && l == -2146826246L) return true;
                if (value is double d && Math.Abs(d - -2146826246.0) < 0.0001) return true;
            }
            catch { /* ignore exception */ }

            // If the value string starts with '#' treat it as an error token
            var s = value.ToString();
            if (!string.IsNullOrEmpty(s) && s.Length > 0 && s[0] == '#')
                return true;

            return false;
        }

        private static object[,] ToTextArray(object[,] values)
        {
            int rows = values.GetLength(0);
            int cols = values.GetLength(1);
            var result = new object[rows, cols];

            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    result[r, c] = ToTextValue(values[r + 1, c + 1]) ?? string.Empty;
                }
            }

            return result;
        }
        private async Task DeleteOtherSheetsIfWorksheetSnapshotAsync(
              Excel.Workbook workbook)
        {
            if (!_isTypeSheet)
                return;

            await MessageProgressWindowAsync("Deleting sheets for sheet snapshot.");

            int sheetCount = workbook.Worksheets.Count;
            LogDebug($"DeleteOtherSheetsIfWorksheetSnapshotAsync: keeping only \"{_worksheet?.Name}\" out of {sheetCount} sheet(s).");

            for (int i = sheetCount; i >= 1; i--)
            {
                Excel.Worksheet sheet =
                    (Excel.Worksheet)workbook.Worksheets[i];

                if (sheet.Name != _worksheet?.Name)
                {
                    sheet.Delete();
                }

                Marshal.ReleaseComObject(sheet);
            }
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
            if (_win == null || _win.Dispatcher == null)
                return Task.CompletedTask;

            try
            {
                var op = _win.Dispatcher.InvokeAsync(
                    () =>
                    {
                        _win.SetProcessMessage(message);
                    },
                    DispatcherPriority.Normal);

                return op.Task;
            }
            catch (TaskCanceledException)
            {
                // Dispatcher was shutting down mid-invoke (e.g. window closing) - can be ignored as expected.
                return Task.CompletedTask;
            }
            catch (Exception ex)
            {
                LogUtility.LogException(ex);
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
            public static Task Run(SynchronizationContext? context, System.Action action)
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

        private Task RunExcelAsync(System.Action action) => ExcelStaDispatcher.Run(_excelContext, action);

        private Task<T> RunExcelAsync<T>(Func<T> func) => ExcelStaDispatcher.Run(_excelContext, func);

        private static void LogDebug(string? msg) => LogUtility.LogDebug(msg);
        private static void LogWarn(string? msg) => LogUtility.LogWarn(msg);
        private static void LogError(Exception ex, string? msg = null)
        {
            if (msg == null)
                LogUtility.LogException(ex);
            else
                LogUtility.LogError($"{msg} :: {ex}");
        }
    }
#nullable enable
}
