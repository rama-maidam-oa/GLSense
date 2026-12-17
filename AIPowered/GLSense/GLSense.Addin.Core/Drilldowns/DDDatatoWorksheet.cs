// DDDatatoWorksheet.cs in GLSense.Addin.Core
// Ported from GLSense\Drilldowns\DDDatatoWorksheet.cs (FinalWorkingCode).
//
// This class writes the JSON API drilldown response into a new/existing Excel
// worksheet: creates/reuses the worksheet, builds header/data columns, applies
// per-column number formats and subtotals, writes rows via a single Value2 array
// assignment, wraps the range in a ListObject/table, adds subledger-link/attachment/
// custom-drilldown hyperlinks, and finalizes header-block formatting + tab color +
// ribbon state.
//
// Public contract preserved EXACTLY (two sibling files being ported in parallel -
// DD_BL.cs/DD_JL.cs/DD_SL.cs - construct this class with this exact constructor and
// call `await dataToSheet.DD_DatetoWorksheet();`):
//   public DDDatatoWorksheet(Excel.Application xlapp, object drillValues, string dDType, string drilldownParts, CancellationToken token = default, GLWaitWindow win = null)
//   public async Task DD_DatetoWorksheet()
//
// Threading/COM-apartment note (preserved from the original): this class is
// constructed and awaited from Excel's STA thread context (via DD_BL/DD_JL/DD_SL,
// themselves dispatched from ribbon click handlers). All direct Excel.* COM access
// below happens synchronously on that same thread; the only cross-thread hop is the
// existing DD_win.Dispatcher.InvokeAsync(...) fire-and-forget progress-text updates,
// which only touch the WPF wait window (not Excel COM objects), exactly as in the
// original.
//
// Re-pointing applied here (logic/layout/formatting/business rules unchanged):
//   - namespace GLSense.Drilldowns -> GLSense.Addin.Core.Drilldowns.
//   - LogUtility.* (static) -> ServiceLocator.Logger.* (instance via context).
//   - GLSense.Common.DrilldownType/DrilldownMetadata and GLSense.Helpers.DrilldownHelpers
//     -> ported into GLSense.Addin.Core.Common / GLSense.Addin.Core.Helpers (these three
//     small files did not exist yet in this project and were added as direct
//     dependencies of this class - see the header comments in those files).
//   - GLSense.Utilities.CommonFunctions -> GLSense.Addin.Core.Utilities.CommonFunctions
//     (SanitizeSheetName, EscapeXml, GLSenseMessage - all already ported there).
//   - System.Windows.Forms MessageBoxIcon/MessageBoxButtons -> System.Windows
//     MessageBoxImage/MessageBoxButton (this project has no WinForms reference; the
//     enum member names used here - Error/OK - exist under both).
//   - AddinModule.RibbonHelper.ApplyState("ApplySheetActiveState") ->
//     ServiceLocator.RibbonController?.SetState("ApplySheetActiveState").
//   - GLWaitWindow (the `win` ctor parameter) is received ALREADY-SHOWN by the caller
//     (DD_BL/DD_JL/DD_SL create it, call Show()/StartMonitoring() before constructing
//     this class) - confirmed from the original source, which never calls
//     win.Show()/win.StartMonitoring() itself, only win.Dispatcher.InvokeAsync(() =>
//     win.SetProcessMessage(...)) for progress text and win.RequestClose() in the
//     no-records path. That exact division of responsibility is preserved: this class
//     never shows/creates a second progress window.
//   - The old file did not manually release any COM objects (no
//     Marshal.ReleaseComObject calls), so ExcelComHelper.SafeRelease is not introduced
//     here - nothing to replace.
//   - CancellationToken: the ctor's `token` parameter (optional, default) is stored in
//     Dd_token and threaded through exactly at the same points the original checked it
//     (Dd_token.ThrowIfCancellationRequested()) - no new checks added, none removed.
using GLSense.Addin.Core.Common;
using GLSense.Addin.Core.Helpers;
using GLSense.Addin.Core.Infrastructure;
using GLSense.Addin.Core.Utilities;
using GLSense.Addin.Core.Views;
using Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Buffers;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Json.Nodes;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Threading;
using System.Windows;
using System.Xml;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;

namespace GLSense.Addin.Core.Drilldowns
{
    public class DDDatatoWorksheet
    {
        private Excel.Application DD_ExcelApp { get; }
        private readonly string DD_Type;
        private readonly string DD_Parts;

        // OISR-22828: the sheet this run added (null when it reused an existing drilldown
        // sheet). Deleted again if the write is cancelled, so a cancel no longer leaves a
        // half-built drilldown sheet behind. WasCancelled tells the caller it happened,
        // since each stage swallows the OperationCanceledException.
        private Excel.Worksheet _createdSheet;

        // OISR-22830: optional step reporting (the Process screen shows it above its busy timer).
        public Action<string> StatusCallback { get; set; }

        private void ReportStep(string step)
        {
            try { StatusCallback?.Invoke(step); }
            catch (Exception ex) { ServiceLocator.Logger.LogWarn($"DDDatatoWorksheet.ReportStep: {ex.Message}"); }
        }
        public bool WasCancelled { get; private set; }
        private static readonly string DD_DummyCol = "DUMMYCOL";
        private readonly object DD_DrillValues;
        private CancellationToken Dd_token { get; }
        private string DD_TableObjname;
        private GLWaitWindow DD_win { get; }

        // Regression-pattern fix: DD_DatetoWorksheet() used to fetch DD_ExcelApp.ActiveWorkbook
        // fresh here AND again, independently, in CreateCustomDrilldownXMLPart later in the
        // same run - two separate cross-AppDomain COM fetches for what should be the same
        // workbook within one drilldown-to-worksheet operation. Each fetch is the same "COM
        // object fetched fresh deep in an async drilldown chain" pattern that threw an
        // InvalidCastException crossing the host<->Addin.Core AppDomain boundary in
        // SanitizeSheetName (see that fix's comment). Caching it once here and having every
        // other method on this instance reuse the cached value halves the number of risky
        // cross-domain fetches per run instead of repeating it.
        private Excel.Workbook _ddWorkbook;

        // Display/column names of locally saved metadata entries whose enabledFlag is not "Y"
        // (see FilterDisabledLocalColumns). IncludeMissingRecordKeys skips these so a disabled
        // column isn't re-added from the records' own keys. Empty unless local metadata is used.
        private readonly HashSet<string> _disabledLocalColumns = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public DDDatatoWorksheet(Excel.Application xlapp, object drillValues, string dDType, string drilldownParts, CancellationToken token = default, GLWaitWindow win = null)
        {
            DD_ExcelApp = xlapp;
            if (win != null)
            {
                DD_win = win;
            }
            else
            {
                DD_win = null;
            }

            Dd_token = token;

            DD_Type = dDType;
            DD_Parts = drilldownParts;
            DD_DrillValues = drillValues;
        }
        public async Task DD_DatetoWorksheet()
        {
            using (ServiceLocator.Logger.BeginLogScope($"DD_DatetoWorksheet ({DD_Type})"))
            {
            ServiceLocator.Logger.LogDebug($"DDDatatoWorksheet.DD_DatetoWorksheet started. DD_Type={DD_Type}, DD_Parts={DD_Parts}");

            bool snapshotTaken = false;
            bool originalScreenUpdating = true;
            bool originalDisplayAlerts = true;
            bool originalEnableEvents = true;
            bool originalDisplayStatusBar = true;
            Excel.XlCalculation originalCalculation = Excel.XlCalculation.xlCalculationAutomatic;

            try
            {

                if (DD_ExcelApp != null)
                {
                    snapshotTaken = true;
                    originalScreenUpdating = DD_ExcelApp.ScreenUpdating;
                    originalDisplayAlerts = DD_ExcelApp.DisplayAlerts;
                    originalEnableEvents = DD_ExcelApp.EnableEvents;
                    originalDisplayStatusBar = DD_ExcelApp.DisplayStatusBar;
                    originalCalculation = DD_ExcelApp.Calculation;

                    DD_ExcelApp.ScreenUpdating = false;
                    DD_ExcelApp.DisplayAlerts = false;
                    DD_ExcelApp.EnableEvents = false;
                    DD_ExcelApp.DisplayStatusBar = false;
                    DD_ExcelApp.Calculation = Excel.XlCalculation.xlCalculationManual;
                }

                Excel.Workbook ActWrkBook = _ddWorkbook ??= DD_ExcelApp.ActiveWorkbook;

                DD_TableObjname = "ORB_DD_" + DateTime.Now.ToString("ddMMyyyyhhmm");
                Dictionary<string, string> DataTypeDict = new Dictionary<string, string>();
                Dictionary<string, string> FormatDict = new Dictionary<string, string>();
                Dictionary<string, string> SubTotalsDict = new Dictionary<string, string>();
                List<string> DisplayColumnName = new List<string>();
                List<string> ActualColumnName = new List<string>();

                Dd_token.ThrowIfCancellationRequested();

                DrillDownQueryData drillsData = TryDeserializeDrillData(DD_DrillValues);

                if (drillsData == null || drillsData.records.Length == 0)
                {
                    HandleNoRecords(DD_Type, drillsData?.msg ?? "No records exists");
                    return;
                }

                if (DD_win != null)
                    _ = DD_win.Dispatcher.InvokeAsync(() =>
                          DD_win.SetProcessMessage("Extracting meta data..."));

                var metadataDict = ExtractMetadata(drillsData, DataTypeDict, FormatDict, SubTotalsDict, ActualColumnName, DisplayColumnName);

                Dd_token.ThrowIfCancellationRequested();

                long lastRow = 5 + drillsData.records.Length;
                int lastColumn = DisplayColumnName.Count > 0 ? DisplayColumnName.Count : -1;

                // Check Excel row limitation before attempting to write data.
                try
                {
                    long maxRows = 1048576;

                    if (lastRow > maxRows)
                    {
                        var msg = $"The number of records ({drillsData.records.Length}) requires {lastRow} rows which exceeds Excel's maximum rows ({maxRows}).";

                        HandleNoRecords(DD_Type, msg);
                        return;
                    }
                }
                catch (Exception ex)
                {
                    // If anything goes wrong determining the sheet limit, log and continue (so existing behavior remains)
                    ServiceLocator.Logger.LogException(ex, "Error checking Excel row limitation.");
                }

                if (lastColumn == -1)
                {
                    // Ported from FinalWorkingCode's identical hardening: every other
                    // early-exit in this method (no records, row-limit exceeded,
                    // array-copy failure, worksheet-prep failure) tells the user something
                    // via HandleNoRecords - this one used to just return with nothing
                    // logged and nothing shown, which is exactly what made the underlying
                    // metadata-empty bug above so hard to notice. Kept as a defensive
                    // fallback in case column detection ever comes back empty for some
                    // other reason.
                    ServiceLocator.Logger.LogWarn($"DDDatatoWorksheet.DD_DatetoWorksheet: no columns could be determined from metadata or record keys (DD_Type={DD_Type}) - nothing to write.");
                    HandleNoRecords(DD_Type, "Unable to determine columns for this drilldown. Refer Excel logs for more information.");
                    return;
                }

                // OISR-22830: for a large output, build the cell array on a worker thread while
                // this thread keeps pumping messages, so Excel and the wait window stay responsive
                // (273,117 rows x 95 columns took 56 s here, all of it "Not Responding").
                bool largeOutput = drillsData.records.Length > LargeOutputRowThreshold;
                ReportStep($"Preparing {drillsData.records.Length:N0} rows for Excel...");
                object[,] sampleobj = largeOutput
                    ? RunOnWorkerWhilePumping(() => PrepareDataArray(drillsData, DisplayColumnName, ActualColumnName, DataTypeDict))
                    : PrepareDataArray(drillsData, DisplayColumnName, ActualColumnName, DataTypeDict);

                if (largeOutput)
                {
                    // The cell array now holds everything that is written; let the parsed records go.
                    drillsData.records = null;
                }

                if (sampleobj == null)
                {
                    if (Dd_token.IsCancellationRequested)
                        return;
                    HandleNoRecords(DD_Type, "Error in copying data to array. Refer excel logs for more information.");
                    return;
                }

                ReportStep("Creating the drilldown sheet...");
                Excel.Worksheet ws = PrepareWorksheet(DD_Parts, ActWrkBook);

                if (ws == null)
                {
                    HandleNoRecords(DD_Type, "Error in getting/setting worksheet. Refer excel logs for more information.");
                    return;
                }

                ReportStep("Applying column formats...");
                ApplyDataFormats(ws, lastRow, DisplayColumnName, ActualColumnName, DataTypeDict, FormatDict, SubTotalsDict);
                ReportStep("Writing rows to the sheet...");
                PopulateSheet(ws, sampleobj, lastRow, lastColumn, ActualColumnName);
                ReportStep("Applying links, table and formats...");
                ApplyFormatting(ws, lastRow, lastColumn, DD_TableObjname, metadataDict, DD_Type);

                ReportStep("Finishing the sheet...");
                FinalizeSheet(ws, lastColumn, DD_Type, DD_Parts);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "DDDatatoWorksheet.DD_DatetoWorksheet");
            }
            finally
            {
                // Before restoring DisplayAlerts, so the delete doesn't prompt.
                DiscardSheetIfCancelled();

                if (snapshotTaken && DD_ExcelApp != null)
                {
                    try
                    {
                        DD_ExcelApp.ScreenUpdating = originalScreenUpdating;
                        DD_ExcelApp.DisplayAlerts = originalDisplayAlerts;
                        DD_ExcelApp.EnableEvents = originalEnableEvents;
                        DD_ExcelApp.DisplayStatusBar = originalDisplayStatusBar;
                        DD_ExcelApp.Calculation = originalCalculation;
                    }
                    catch (Exception restoreEx)
                    {
                        ServiceLocator.Logger.LogException(restoreEx, "Error restoring Excel settings after drilldown.");
                    }
                }
            }

            await Task.CompletedTask;
            }
        }
        private void DiscardSheetIfCancelled()
        {
            if (!Dd_token.IsCancellationRequested)
                return;

            WasCancelled = true;
            if (_createdSheet == null)
            {
                ServiceLocator.Logger.LogWarn("DDDatatoWorksheet: drilldown write cancelled; an existing sheet was being reused, so it was left as is.");
                return;
            }

            try
            {
                string name = _createdSheet.Name;
                _createdSheet.Delete();
                ServiceLocator.Logger.LogWarn($"DDDatatoWorksheet: drilldown write cancelled; removed the partially built sheet '{name}'.");
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "DDDatatoWorksheet: failed to remove the partially built sheet after cancel.");
            }
            finally
            {
                _createdSheet = null;
            }
        }

        private void FinalizeSheet(Excel.Worksheet ws, int lastColumn, string ddType, object objStr)
        {
            ServiceLocator.Logger.LogDebug("Applying final formats to drilldown worksheet.");

            // Safely split the incoming object into string array (handles nulls)
            var listValues = objStr?.ToString()?.Split('*') ?? Array.Empty<string>();

            Excel.Range fr;

            try
            {
                Dd_token.ThrowIfCancellationRequested();

                if (DD_win != null)
                    _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage("Applying header format..."));
                // Header block formatting (rows 1–3, up to the last column)
                fr = ws.Range[ws.Cells[1, 1], ws.Cells[3, lastColumn]];
                fr.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(21, 96, 130));
                HideWorksheetMarker(ws);

                // A1: Title based on DDType
                var a1 = ws.Range["A1"];
                var ddEnum = DrilldownHelpers.ParseOrDefault(ddType, fallback: DrilldownType.BL);

                // Set display name
                a1.Value = DrilldownMetadata.GetDisplay(ddEnum);

                a1.Font.Size = 12;
                a1.Font.Color = ColorTranslator.ToOle(Color.White);

                Dd_token.ThrowIfCancellationRequested();

                // C1: Timestamp
                var c1 = ws.Range["C1"];
                c1.Value = "Downloaded on : " + DateTime.Now.ToString("dd-MMM-yyyy hh:mm:ss tt");
                c1.Font.Size = 10;
                c1.Font.Color = ColorTranslator.ToOle(Color.White);

                // C2: Time Zone
                var c2 = ws.Range["C2"];
                c2.Value = $"Time Zone: {TimeZoneInfo.Local.DisplayName}";
                c2.Font.Size = 10;
                c2.Font.Color = ColorTranslator.ToOle(Color.White);

                // A2: Reference (ListValues[1] if present)
                var a2 = ws.Range["A2"];
                a2.Value = "Reference : " + (listValues.Length > 1 ? listValues[1] : string.Empty);
                a2.Font.Size = 10;
                a2.Font.Color = ColorTranslator.ToOle(Color.White);

                // A3: Additional text (ListValues[4] if present)
                var a3 = ws.Range["A3"];
                a3.Value = (listValues.Length > 4 ? listValues[4] : string.Empty);
                a3.Font.Size = 10;
                a3.Font.Color = ColorTranslator.ToOle(Color.White);

                if (DD_win != null)
                    _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage("Applying excel sheet tab color..."));

                ws.Tab.Color = DrilldownMetadata.GetOleColor(ddEnum);

                // OISR-23184: a reused sheet keeps the window's old scroll position; show the new data from A1.
                ws.Activate();
                DD_ExcelApp.Goto(ws.Range["A1"], true);

                if (DD_win != null)
                    _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage("Modifying the ribbon state..."));

                ServiceLocator.RibbonController?.SetState("ApplySheetActiveState");
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Exception in finalizing drilldown sheet");
            }
            finally
            {
                ServiceLocator.Logger.LogDebug("Applying final formats completed.");
            }
        }

        private void ApplyFormatting(
                Excel.Worksheet ws,
                long lastRow,
                int lastColumn,
                string tableObjName,
                Dictionary<string, Dictionary<string, object>> metadataDict,
                string ddType)
        {
            ServiceLocator.Logger.LogDebug("Applying formats to drilldown worksheet like customdrilldown, attachments, etc.");

            try
            {
                Dd_token.ThrowIfCancellationRequested();

                if (!HasValidRange(lastRow, lastColumn) || ws == null)
                {
                    return;
                }

                var listObject = CreateListObject(ws, lastRow, lastColumn, tableObjName);

                if (listObject == null)
                {
                    return;
                }

                var customDrilldownExists = ApplyPerColumnFormatting(
                    ws,
                    lastColumn,
                    metadataDict,
                    ddType,
                    tableObjName);

                if (customDrilldownExists)
                {
                    CreateCustomDrilldownXMLPart(ws.Name, metadataDict);
                }

                ApplyTablePostFormatting(listObject);

                HideInternalColumns(listObject);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex);
            }
        }

        private static bool HasValidRange(long lastRow, int lastColumn)
        {
            return lastRow >= 1 && lastColumn >= 1;
        }

        private Excel.ListObject CreateListObject(
            Excel.Worksheet ws,
            long lastRow,
            int lastColumn,
            string tableObjName)
        {
            try
            {
                Dd_token.ThrowIfCancellationRequested();

                if (DD_win != null)
                    _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage("Creating excel data table object..."));

                var srcRange = ws.Range[ws.Cells[5, 1], ws.Cells[lastRow, lastColumn]];

                var listObj = ws.ListObjects.Add(
                    Excel.XlListObjectSourceType.xlSrcRange,
                    srcRange,
                    Type.Missing,
                    Excel.XlYesNoGuess.xlYes,
                    Type.Missing);

                listObj.Name = tableObjName;
                listObj.TableStyle = "TableStyleLight9";

                return listObj;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Error creating ListObject.");
                return null;
            }
        }

        private bool ApplyPerColumnFormatting(
            Excel.Worksheet ws,
            int lastColumn,
            Dictionary<string, Dictionary<string, object>> metadataDict,
            string ddType,
            string tableObjName)
        {
            var customDrilldownExists = false;

            for (int columnIndex = 1; columnIndex <= lastColumn; columnIndex++)
            {
                var aliasColName = GetCellTextSafe(ws, 5, columnIndex);
                var actualColName = GetCellTextSafe(ws, 4, columnIndex);

                ApplySubledgerLinkStyling(
                    ws,
                    ddType,
                    aliasColName,
                    actualColName,
                    tableObjName);

                ApplyAttachmentHyperlinks(
                    ws,
                    ddType,
                    aliasColName,
                    actualColName,
                    tableObjName);

                ApplyFullJournalEntryHyperlinks(
                    ws,
                    ddType,
                    aliasColName,
                    actualColName,
                    tableObjName);

                customDrilldownExists |= ApplyCustomDrilldownAndFormula(
                    ws,
                    metadataDict,
                    aliasColName,
                    actualColName,
                    tableObjName);
            }

            return customDrilldownExists;
        }

        private static string GetCellTextSafe(Excel.Worksheet ws, int row, int column)
        {
            try
            {
                var rng = (Excel.Range)ws.Cells[row, column];
                var value = rng.Value2;
                return value != null ? value.ToString() : DD_DummyCol;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogDebug($"DDDatatoWorksheet.GetCellTextSafe: failed reading cell [{row},{column}], defaulting to '{DD_DummyCol}': {ex.Message}");
                return DD_DummyCol;
            }
        }

        private void ApplySubledgerLinkStyling(
            Excel.Worksheet ws,
            string ddType,
            string aliasColName,
            string actualColName,
            string tableObjName)
        {
            Dd_token.ThrowIfCancellationRequested();

            if (!IsJournalOrSubledger(ddType))
            {
                return;
            }

            if (!IsSubledgerColumn(aliasColName, actualColName))
            {
                return;
            }

            try
            {
                if (DD_win != null)
                    _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage("Applying subledger cell format like hyperlink..."));

                var dataBody = ws.ListObjects[tableObjName]
                    .ListColumns[aliasColName]?
                    .DataBodyRange;

                if (dataBody == null)
                {
                    return;
                }

                StyleAsLink(dataBody);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, $"Error styling drilldown column '{aliasColName}'.");
            }
        }

        // Double-click columns (SUBLEDGER_DRILL_DOWN, VIEW_FULL_JOURNAL_ENTRY) look like Excel links: single underline
        // and the Office hyperlink blue #0563C1 (BGR 0xC16305). OISR-23022: both use this one helper - the subledger
        // column was pure blue (#0000FF), so the two columns showed different blues.
        private static void StyleAsLink(Excel.Range range)
        {
            range.Font.Underline = Excel.XlUnderlineStyle.xlUnderlineStyleSingle;
            range.Font.Color = 0xC16305;
        }

        // "JE" (Full Journal Entry, OISR-22823) is journal data too: it gets the same subledger
        // and attachment links as a journals sheet.
        private static bool IsJournalOrSubledger(string ddType)
        {
            return ddType == "JL" || ddType == "BL_JL" || ddType == "JE";
        }

        private static bool IsSubledgerColumn(string aliasColName, string actualColName)
        {
            return StringEquals(aliasColName, "SUB_DRILL_DOWN") ||
                   StringEquals(aliasColName, "SUBLEDGER_DRILL_DOWN") ||
                   StringEquals(actualColName, "SUB_DRILL_DOWN") ||
                   StringEquals(actualColName, "SUBLEDGER_DRILL_DOWN");
        }

        private static bool StringEquals(string value, string compareTo)
        {
            return string.Equals(value, compareTo, StringComparison.OrdinalIgnoreCase);
        }

        private void ApplyAttachmentHyperlinks(
            Excel.Worksheet ws,
            string ddType,
            string aliasColName,
            string actualColName,
            string tableObjName)
        {
            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage("Applying attachment hyperlinks..."));

            if (!IsJournalOrSubledger(ddType))
            {
                return;
            }

            if (!IsAttachmentColumn(aliasColName, actualColName))
            {
                return;
            }

            var range = GetColumnDataBodyRange(ws, tableObjName, aliasColName, "attachment links");
            if (range == null)
            {
                return;
            }

            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage("Adding attachment hyperlinks..."));
            AddSelfHyperlinks(ws, range, "Journals Attachments Link", "attachment hyperlink");
        }

        // OISR-23022: one hyperlink per non-empty cell of a one-column table range, each pointing at its own cell (the
        // host's SheetFollowHyperlink handler reads the clicked cell and the ScreenTip). Values are read in one call and
        // the addresses built here, so a row costs a Range lookup + Hyperlinks.Add - the old per-cell loop also
        // enumerated the cell and read Value2/Value/Address (~6 Excel calls a row): 47,754 full journal entry links
        // took 4 min 3 s on Excel's thread. Excel can't create separate per-cell links in one call (a multi-cell
        // Hyperlinks.Add or a paste makes ONE link spanning the range, which loses the clicked row).
        private void AddSelfHyperlinks(Excel.Worksheet ws, Excel.Range columnRange, string screenTip, string logContext)
        {
            int firstRow = columnRange.Row;
            string col = ColumnLetters(columnRange.Column);
            object raw = columnRange.Value2;
            object[,] values = raw as object[,];
            int count = values != null ? values.GetLength(0) : 1;
            int lb0 = values != null ? values.GetLowerBound(0) : 0, lb1 = values != null ? values.GetLowerBound(1) : 0;
            var links = ws.Hyperlinks;

            for (int i = 0; i < count; i++)
            {
                Dd_token.ThrowIfCancellationRequested();
                var displayText = (values != null ? values[lb0 + i, lb1] : raw)?.ToString();
                if (string.IsNullOrWhiteSpace(displayText))
                    continue;

                string address = "$" + col + "$" + (firstRow + i);
                try
                {
                    links.Add(
                        Anchor: ws.Range[address],
                        Address: string.Empty,
                        SubAddress: address,
                        ScreenTip: screenTip,
                        TextToDisplay: displayText);
                }
                catch (Exception ex)
                {
                    ServiceLocator.Logger.LogException(ex, $"Error adding {logContext} to '{ws.Name}'!{address}");
                }
            }
        }

        private static string ColumnLetters(int column)
        {
            string letters = string.Empty;
            for (int n = column; n > 0; n = (n - 1) / 26)
                letters = (char)('A' + (n - 1) % 26) + letters;
            return letters;
        }

        private static bool IsAttachmentColumn(string aliasColName, string actualColName)
        {
            return StringEquals(aliasColName, "ATTACHMENT") ||
                   StringEquals(actualColName, "ATTACHMENT");
        }

        private static Excel.Range GetColumnDataBodyRange(
            Excel.Worksheet ws,
            string tableObjName,
            string columnName,
            string logContext)
        {
            Excel.Range dummyRange = null;
            try
            {
                var range = ws.ListObjects[tableObjName]
                    .ListColumns[columnName]?
                    .DataBodyRange;

                if (range != null)
                {
                    ServiceLocator.Logger.LogDebug(
                        $"Applying {logContext} for column {columnName} and for range {range.Address}.");
                }

                return range;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex);
                return dummyRange;
            }
        }

        // OISR-22823: on a journal sheet, the VIEW_FULL_JOURNAL_ENTRY cells open the row's full journal entry
        // (DrilldownFje reads the row's hidden FJE_DD_PARAMETERS value). Since OISR-23022 they are styled like links and
        // run on a double-click; sheets made before that have per-cell hyperlinks, which the host's SheetFollowHyperlink
        // handler still recognises by their ScreenTip (FullJournalEntryScreenTip).
        internal const string FullJournalEntryColumn = "VIEW_FULL_JOURNAL_ENTRY";
        internal const string FullJournalEntryParamsColumn = "FJE_DD_PARAMETERS";
        internal const string FullJournalEntryScreenTip = "View Full Journal Entry";

        private void ApplyFullJournalEntryHyperlinks(
            Excel.Worksheet ws,
            string ddType,
            string aliasColName,
            string actualColName,
            string tableObjName)
        {
            // Not on a Full Journal Entry sheet itself: every row there is the same journal entry.
            if (!IsJournalOrSubledger(ddType) || ddType == "JE")
            {
                return;
            }

            if (!StringEquals(aliasColName, FullJournalEntryColumn) &&
                !StringEquals(actualColName, FullJournalEntryColumn))
            {
                return;
            }

            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage("Styling full journal entry links..."));

            var range = GetColumnDataBodyRange(ws, tableObjName, aliasColName, "full journal entry links");
            if (range == null)
            {
                return;
            }

            // OISR-23022: no hyperlink objects. The column is only styled like a link (two calls for the whole column)
            // and a DOUBLE-CLICK on a cell runs that row's full journal entry (host AddinModule SheetBeforeDoubleClick ->
            // DispatchFullJournalEntryHyperlink). One Hyperlinks.Add per row took ~5.3 ms on Excel's thread - 47,754
            // rows = 4 min 12 s of a 4 min 48 s journal drilldown - and a sheet holds at most 66,530 hyperlinks.
            StyleAsLink(range);
        }

        private bool ApplyCustomDrilldownAndFormula(
            Excel.Worksheet ws,
            Dictionary<string, Dictionary<string, object>> metadataDict,
            string aliasColName,
            string actualColName,
            string tableObjName)
        {
            if (metadataDict == null ||
                metadataDict.Count == 0 ||
                !metadataDict.ContainsKey(aliasColName))
            {
                return false;
            }

            var dictItem = metadataDict[aliasColName];

            var drilldownConfig = GetDictionaryValue(dictItem, "customDrilldownConfig");
            var customFormula = GetDictionaryValue(dictItem, "customFormula");

            ApplyCustomFormula(
                ws,
                dictItem,
                customFormula,
                aliasColName,
                actualColName,
                tableObjName);

            var hasCustomDrilldown = ApplyCustomDrilldownLinks(
                ws,
                drilldownConfig,
                aliasColName,
                actualColName,
                tableObjName);

            return hasCustomDrilldown;
        }

        private static string GetDictionaryValue(
            Dictionary<string, object> dict,
            string key)
        {
            return dict.ContainsKey(key) ? dict[key].ToString() ?? string.Empty : string.Empty;
        }

        private void ApplyCustomFormula(
            Excel.Worksheet ws,
            Dictionary<string, object> dictItem,
            string customFormula,
            string aliasColName,
            string actualColName,
            string tableObjName)
        {

            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage("Adding/Inserting custom formulas..."));

            if (string.IsNullOrEmpty(customFormula))
            {
                return;
            }

            var range = GetColumnDataBodyRange(ws, tableObjName, aliasColName, "custom drilldown formula");
            if (range == null)
            {
                return;
            }

            EnsureTextDataTypeUsesGeneral(dictItem, range, actualColName, customFormula);

            try
            {
                range.Value2 = "=" + customFormula;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(
                    ex,
                    $"Error setting custom formula for column {actualColName}. Formula: {customFormula}. " +
                    "Either the formula is incorrect or referenced columns are missing.");
            }
        }

        private static void EnsureTextDataTypeUsesGeneral(
            Dictionary<string, object> dictItem,
            Excel.Range range,
            string actualColName,
            string formula)
        {
            try
            {
                if (dictItem.TryGetValue("dataType", out var dt) &&
                    string.Equals(dt.ToString(), "TEXT", StringComparison.OrdinalIgnoreCase))
                {
                    range.NumberFormat = AppConstants.General;
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(
                    ex,
                    $"Error setting column format for custom formula column {actualColName}. Formula: {formula}");
            }
        }

        private bool ApplyCustomDrilldownLinks(
            Excel.Worksheet ws,
            string drilldownConfig,
            string aliasColName,
            string actualColName,
            string tableObjName)
        {
            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage("Adding custom drilldown links..."));

            if (string.IsNullOrEmpty(drilldownConfig))
            {
                return false;
            }

            var range = GetCustomDrilldownRange(ws, tableObjName, aliasColName, actualColName);
            if (range == null)
            {
                return true; // config exists even if range failed
            }

            AddSelfHyperlinks(ws, range, "Custom Drilldown", "custom drilldown hyperlink");

            return true;
        }

        private Excel.Range GetCustomDrilldownRange(
            Excel.Worksheet ws,
            string tableObjName,
            string aliasColName,
            string actualColName)
        {
            Excel.Range dummyRange = null;
            try
            {
                Dd_token.ThrowIfCancellationRequested();

                var range = ws.ListObjects[tableObjName]
                    .ListColumns[aliasColName]?
                    .DataBodyRange;

                if (range != null)
                {
                    ServiceLocator.Logger.LogDebug(
                        $"Applying custom drilldown links for column {aliasColName} and for range {range.Address}.");
                }

                return range;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogError(
                    $"{MethodBase.GetCurrentMethod().Name}|Issue in setting the column range for custom drilldown configuration. " +
                    $"Column Name [ {actualColName} ] and display name [{aliasColName} ]",
                    ex);
                return dummyRange;
            }
        }

        private void ApplyTablePostFormatting(Excel.ListObject listObject)
        {
            try
            {
                if (DD_win != null)
                    _ = DD_win.Dispatcher.InvokeAsync(() =>
                        DD_win.SetProcessMessage("Formatting excel table object..."));
                var range = listObject.Range;
                range.Columns.AutoFit();
                range.Font.Size = 9;
            }
            catch (Exception ex)
            {
                // ignore per original VB behavior - but log for diagnostics
                ServiceLocator.Logger.LogWarn($"DDDatatoWorksheet.ApplyTablePostFormatting: failed to auto-fit/format table (ignored): {ex.Message}");
            }
        }

        private void HideInternalColumns(Excel.ListObject listObject)
        {
            foreach (Excel.Range colHdr in listObject.HeaderRowRange)
            {
                Dd_token.ThrowIfCancellationRequested();

                var value = colHdr.Value2 ?? colHdr.Value;
                var text = value?.ToString();

                if (IsInternalHeader(text))
                {
                    colHdr.EntireColumn.Hidden = true;
                }
            }
        }

        private static bool IsInternalHeader(string headerText)
        {
            if (string.IsNullOrEmpty(headerText))
            {
                return false;
            }

            return headerText == "DRILL_DOWN1" ||
                   headerText == "DRILLDOWN1" ||
                   headerText == "DRILL_DOWN2" ||
                   headerText == "DRILLDOWN2" ||
                   headerText == "DRILL_DOWN3" ||
                   headerText == "DRILLDOWN3" ||
                   headerText == "DRILL_DOWN4" ||
                   headerText == "DRILLDOWN4" ||
                   headerText == "SUBLEDGER_VIEW" ||
                   headerText == FullJournalEntryParamsColumn;
        }


        private void CreateCustomDrilldownXMLPart(
            string sheetName,
            Dictionary<string, Dictionary<string, object>> dict)
        {
            if (dict == null || dict.Count == 0)
                return;

            ServiceLocator.Logger.LogDebug("Saving custom drilldown data to excel.");

            var wb = _ddWorkbook ??= DD_ExcelApp?.ActiveWorkbook;
            RemoveExistingDrilldownParts(wb, sheetName);
            AddDrilldownPart(wb, sheetName, dict);
        }

        private void RemoveExistingDrilldownParts(Excel.Workbook wb, string sheetName)
        {
            if (wb?.CustomXMLParts == null || wb.CustomXMLParts.Count == 0)
                return;

            try
            {
                Dd_token.ThrowIfCancellationRequested();

                var cxps = wb.CustomXMLParts;

                // CustomXMLParts collections are 1-based
                for (int i = cxps.Count; i >= 1; i--)
                {
                    var part = cxps[i];
                    var xml = part?.XML;

                    if (ContainsDrilldownSheet(xml, sheetName))
                    {
                        part.Delete();
                    }
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex);
            }
        }

        private static bool ContainsDrilldownSheet(string xml, string sheetName)
        {
            // Require the DRILLDOWNSHEET marker before falling back to the sheet-name substring
            // check. Ported from GLSense\Drilldowns\DDDatatoWorksheet.cs (FinalWorkingCode): a raw
            // substring match against the whole XML risked matching (and deleting) an unrelated
            // CustomXMLPart whose payload happened to contain the sheet name as text - e.g. a
            // DRILLDOWNMETADATA part (Common\DrilldownMetadataXmlStore.cs) storing a raw JSON blob
            // that could contain any string. Both mechanisms are keyed by their own distinct root
            // element, so requiring this one's marker first makes the two impossible to collide.
            return !string.IsNullOrEmpty(xml) &&
                   xml.IndexOf("DRILLDOWNSHEET", StringComparison.OrdinalIgnoreCase) >= 0 &&
                   xml.IndexOf(sheetName, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private void AddDrilldownPart(
            Excel.Workbook wb,
            string sheetName,
            Dictionary<string, Dictionary<string, object>> dict)
        {
            if (wb == null)
                return;

            try
            {
                var xmlDoc = BuildDrilldownDocument(sheetName, dict);
                var xmlString = xmlDoc?.ToString();

                if (string.IsNullOrWhiteSpace(xmlString))
                    return;

                ServiceLocator.Logger.LogDebug("Custom drill down columns JSON details.");
                ServiceLocator.Logger.LogDebug(xmlString);

                wb.CustomXMLParts.Add(xmlString);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex);
            }
        }

        private XDocument BuildDrilldownDocument(
            string sheetName,
            Dictionary<string, Dictionary<string, object>> dict)
        {
            var safeSheetName = CommonFunctions.EscapeXml(sheetName);
            var root = new XElement("DRILLDOWNSHEET", safeSheetName);
            var xmlDoc = new XDocument(root);

            foreach (var dictItem in dict.Values.Where(v => v != null))
            {
                Dd_token.ThrowIfCancellationRequested();
                AddColumnElementIfNeeded(root, dictItem);
            }

            return xmlDoc;
        }

        private static void AddColumnElementIfNeeded(
            XElement root,
            Dictionary<string, object> dictItem)
        {
            var config = GetValueOrEmpty(dictItem, "customDrilldownConfig");
            if (string.IsNullOrWhiteSpace(config))
                return;

            var columnName = CommonFunctions.EscapeXml(GetValueOrEmpty(dictItem, "displayName"));

            var columnElement = new XElement(
                "COLUMNNAME",
                new XAttribute("Name", columnName),
                new XCData(config));

            root.Add(columnElement);
        }

        private static string GetValueOrEmpty(
            Dictionary<string, object> dictItem,
            string key)
        {
            return dictItem.TryGetValue(key, out var value)
                ? value.ToString() ?? string.Empty
                : string.Empty;
        }


        // OISR-22830: outputs above this many rows use the worker-thread array build and the
        // block-wise write. Smaller (everyday) drilldowns keep the original single-pass path.
        internal const int LargeOutputRowThreshold = 50000;
        private const int WriteBlockRows = 20000;

        // Runs pure .NET work (no Excel or WPF objects) on a worker thread and keeps this thread's
        // message loop running until it is done, so the caller resumes on the same thread - no
        // await, so no risk of continuing on a different thread before the Excel writes.
        private static T RunOnWorkerWhilePumping<T>(Func<T> work)
        {
            var dispatcher = Dispatcher.CurrentDispatcher;
            var frame = new DispatcherFrame();
            var task = Task.Run(work);
            task.ContinueWith(_ => dispatcher.BeginInvoke(new System.Action(() => frame.Continue = false)), TaskScheduler.Default);
            Dispatcher.PushFrame(frame);
            return task.GetAwaiter().GetResult();
        }

        // Lets pending messages (Excel UI, wait window, Cancel button) run between write blocks.
        private static void PumpMessages()
        {
            var frame = new DispatcherFrame();
            Dispatcher.CurrentDispatcher.BeginInvoke(DispatcherPriority.Background, new System.Action(() => frame.Continue = false));
            Dispatcher.PushFrame(frame);
        }

        // Writes the cell array (row 0 = header row 5) in blocks of WriteBlockRows rows. Writes go
        // to the captured worksheet, never ActiveSheet, so a user switching sheets mid-write
        // doesn't redirect them. Cancel takes effect between blocks.
        private void WriteInBlocks(Excel.Worksheet ws, object[,] sampleobj, int lastColumn)
        {
            int totalRows = sampleobj.GetLength(0);
            int cols = sampleobj.GetLength(1);

            for (int start = 0; start < totalRows; start += WriteBlockRows)
            {
                Dd_token.ThrowIfCancellationRequested();

                int rows = Math.Min(WriteBlockRows, totalRows - start);
                var block = new object[rows, cols];
                Array.Copy(sampleobj, (long)start * cols, block, 0, (long)rows * cols);

                Excel.Range target = ws.Range[ws.Cells[5 + start, 1], ws.Cells[5 + start + rows - 1, lastColumn]];
                target.Value2 = block;

                int written = start + rows;
                ServiceLocator.Logger.LogDebug($"DDDatatoWorksheet.WriteInBlocks: wrote rows {start + 1}-{written} of {totalRows}.");
                string rowsStep = $"Writing rows {Math.Max(written - 1, 0):N0} of {totalRows - 1:N0}...";
                if (DD_win != null)
                    _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.SetProcessMessage(rowsStep));
                ReportStep(rowsStep);

                PumpMessages();
            }
        }

        private void PopulateSheet(
            Excel.Worksheet ws,
            object[,] sampleobj,
            long lastRow,
            int lastColumn,
            List<string> actualColumnName)
        {
            ServiceLocator.Logger.LogDebug($"Populating drilldown data to worksheet {ws?.Name}");
            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() =>
                  DD_win.SetProcessMessage("Populating sheet with the drilldown data..."));
            try
            {
                if (ws == null) throw new ArgumentNullException(nameof(ws));
                if (lastRow < 5 || lastColumn < 1)
                {
                    ServiceLocator.Logger.LogDebug("Invalid lastRow/lastColumn values; skipping population.");
                    return;
                }

                int loopInt = 0;

                // Data population range (starts at row 5, col 1)
                Excel.Range fr = ws.Range[ws.Cells[5, 1], ws.Cells[lastRow, lastColumn]];
                if (sampleobj == null) throw new ArgumentNullException(nameof(sampleobj));

                if (sampleobj.GetLength(0) - 1 > LargeOutputRowThreshold)
                {
                    // OISR-22830: write a large output in blocks, pumping messages and checking
                    // for Cancel between blocks, instead of one long Range.Value2 call.
                    WriteInBlocks(ws, sampleobj, lastColumn);
                }
                else
                {
                    fr.Value2 = sampleobj; // Use Value2 for COM interop
                }

                ServiceLocator.Logger.LogDebug($"Data population range {fr.Address}");

                if (actualColumnName != null && actualColumnName.Count > 0)
                {
                    loopInt = 1;
                    foreach (string newstr in actualColumnName)
                    {
                        Dd_token.ThrowIfCancellationRequested();
                        Excel.Range rng = (Excel.Range)ws.Cells[4, loopInt];
                        rng.Value2 = newstr;
                        loopInt++;
                    }

                    // If fewer provided headers than columns, fill remainder from first data row
                    if (loopInt <= lastColumn)
                    {
                        for (int c = loopInt; c <= lastColumn; c++)
                        {
                            Dd_token.ThrowIfCancellationRequested();
                            Excel.Range rng = (Excel.Range)ws.Cells[4, c];
                            Excel.Range rng1 = (Excel.Range)ws.Cells[5, c];
                            rng.Value2 = rng1.Value2;
                        }
                    }

                    // Style header row (row 4) font color to white
                    Excel.Range headerRange = ws.Range[ws.Cells[4, 1], ws.Cells[4, lastColumn]];
                    headerRange.Font.Color = ColorTranslator.ToOle(Color.White);
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Error populating drilldown data");
            }
            finally
            {
                ServiceLocator.Logger.LogDebug("Drilldown data populating completed.");
            }
        }

        private void ApplyDataFormats(
            Excel.Worksheet ws,
            long lastRow,
            List<string> displayColumnName,
            List<string> actualColumnName,
            Dictionary<string, string> dataTypeDict,
            Dictionary<string, string> formatDict,
            Dictionary<string,string> subTotalsDict)
        {
            ServiceLocator.Logger.LogDebug("Applying data formats to excel.");

            try
            {
                if (ws == null) throw new ArgumentNullException(nameof(ws));
                if (displayColumnName == null) throw new ArgumentNullException(nameof(displayColumnName));

                dataTypeDict ??= new Dictionary<string, string>();
                formatDict ??= new Dictionary<string, string>();
                subTotalsDict ??= new Dictionary<string, string>();

                int columnIndex = 0;

                for (int i = 0; i < displayColumnName.Count; i++)
                {
                    Dd_token.ThrowIfCancellationRequested();
                    columnIndex++;

                    var displayKey = displayColumnName[i];
                    // actualColumnName is built in lockstep with displayColumnName (both
                    // FillColumnAndTypeInfo and IncludeMissingRecordKeys append to both lists
                    // together for every column), so the same index gives the matching
                    // actual/raw column name for this position.
                    var actualKey = (actualColumnName != null && i < actualColumnName.Count) ? actualColumnName[i] : null;

                    var dataType = GetDictionaryValueOrEmpty(dataTypeDict, displayKey, actualKey);
                    var format = GetDictionaryValueOrEmpty(formatDict, displayKey, actualKey);
                    var subTotalFunction = GetDictionaryValueOrEmpty(subTotalsDict, displayKey, actualKey);

                    var rng = GetColumnRange(ws, lastRow, columnIndex);

                    ApplyColumnFormat(rng, displayKey, dataType, format);

                    if (!string.IsNullOrWhiteSpace(subTotalFunction))
                    {
                        ApplyColumnSubTotals(rng, displayKey, dataType, format, subTotalFunction);
                    }
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Error populating applying data formats");
            }

            ServiceLocator.Logger.LogDebug("Applying data formats to excel completed.");
        }

        // dataTypeDict/formatDict/subTotalsDict are keyed by whatever string FillColumnAndTypeInfo
        // used as "header" (the metadata's displayName) - but the two column-name lists this method
        // receives can be mismatched against that key for a given column (e.g. metadata gives
        // columnName="BEGIN_BALANCE" but displayName="BEGIN BALANCE", so a lookup using only one of
        // the two names can silently miss the dictionary entry and fall back to "General" format
        // with no error). Checking displayKey first, then falling back to actualKey, means either
        // name resolves correctly as long as ONE of them matches the dictionary's key.
        private static string GetDictionaryValueOrEmpty(
            Dictionary<string, string> dict,
            string displayKey,
            string actualKey)
        {
            if (dict.TryGetValue(displayKey, out var value) && !string.IsNullOrEmpty(value))
            {
                return value;
            }

            if (!string.IsNullOrEmpty(actualKey) && dict.TryGetValue(actualKey, out var actualValue) && !string.IsNullOrEmpty(actualValue))
            {
                return actualValue;
            }

            return string.Empty;
        }

        private static Excel.Range GetColumnRange(
            Excel.Worksheet ws,
            long lastRow,
            int columnIndex)
        {
            var endRow = Math.Max(lastRow, 6);
            return ws.Range[ws.Cells[6, columnIndex], ws.Cells[endRow, columnIndex]];
        }

        private void ApplyColumnFormat(
            Excel.Range range,
            string columnKey,
            string dataType,
            string format)
        {
            if (string.IsNullOrEmpty(dataType))
            {
                range.NumberFormat = "General";
                ServiceLocator.Logger.LogDebug($"Applied format \"General\" for range {range.Address}.");
                return;
            }

            ServiceLocator.Logger.LogDebug($"Applying data formats for column {columnKey} and for range {range.Address}.");
            ServiceLocator.Logger.LogDebug($"Data type is {dataType}.");

            var upperType = dataType.ToUpperInvariant();

            Dd_token.ThrowIfCancellationRequested();

            switch (upperType)
            {

                case "TEXT":
                    if (DD_win != null)
                        _ = DD_win.Dispatcher.InvokeAsync(() =>
                            DD_win.SetProcessMessage("Applying text format..."));
                    ApplySpecificFormat(range, format, "@",
                        "Applying default format as there is an exception in reading format information {0}. Default format is \"TEXT\".",
                        "Applying default format as there is no format information. Default format is \"@\".");
                    break;

                case "DECIMAL":
                    if (DD_win != null)
                        _ = DD_win.Dispatcher.InvokeAsync(() =>
                            DD_win.SetProcessMessage("Applying decimal format..."));
                    ApplySpecificFormat(range, format, "#,##0.00_);[Red](#,##0.00)",
                        "Applying default format as there is an exception in reading format information {0}. Default format is \"#,##0.00_);[Red](#,##0.00)\".",
                        "Applying default format as there is no format information. Default format is \"#,##0.00_);[Red](#,##0.00)\".");
                    break;

                case "INTEGER":
                    if (DD_win != null)
                        _ = DD_win.Dispatcher.InvokeAsync(() =>
                            DD_win.SetProcessMessage("Applying integer format..."));
                    ApplySpecificFormat(range, format, "0_);[Red](0)",
                        "Applying default format as there is an exception in reading format information {0}. Default format is \"0_);[Red](0)\".",
                        "Applying default format as there is no format information. Default format is \"0_);[Red](0)\".");
                    break;

                case "DATE":
                    if (DD_win != null)
                        _ = DD_win.Dispatcher.InvokeAsync(() =>
                            DD_win.SetProcessMessage("Applying date format..."));
                    ApplySpecificFormat(range, format, "m/d/yyyy",
                        "Applying default format as there is an exception in reading format information {0}. Default format is \"m/d/yyyy\".",
                        "Applying default format as there is no format information. Default format is \"m/d/yyyy\".");
                    break;

                default:
                    if (DD_win != null)
                        _ = DD_win.Dispatcher.InvokeAsync(() =>
                          DD_win.SetProcessMessage("Applying default (general) format..."));
                    range.NumberFormat = AppConstants.General;
                    ServiceLocator.Logger.LogDebug($"Unknown data type \"{dataType}\". Applied format \"General\".");
                    break;
            }
        }
        private void ApplyColumnSubTotals(
            Excel.Range range,
            string columnKey,
            string dataType,
            string format,
            string funcName)
        {

            ServiceLocator.Logger.LogDebug($"Applying sub totals for column {columnKey} and range {range?.Address}.");

            Dd_token.ThrowIfCancellationRequested();

            if (DD_win != null)
            {
                _ = DD_win.Dispatcher.InvokeAsync(() =>
                DD_win.SetProcessMessage($"Applying sub totals for column \"{columnKey}\""));
            }

            // Determine cell format
            string funcFormat = GetFormatForDataType(dataType, format);

            ApplySubTotalFunction(range, funcName, funcFormat);

        }
        private static string GetFormatForDataType(string dataType, string overrideFormat)
        {
            const string defaultNumericFormat = "#,##0";
            if (string.IsNullOrWhiteSpace(dataType))
                return defaultNumericFormat;

            var upper = dataType.ToUpperInvariant();
            if ((upper == "DECIMAL" || upper == "INTEGER") && !string.IsNullOrWhiteSpace(overrideFormat))
                return overrideFormat;

            return defaultNumericFormat;
        }

        private static void ApplySubTotalFunction(
        Excel.Range range,
        string funcName,
        string funcFormat)
        {
            if (range == null) return;
            if (string.IsNullOrWhiteSpace(funcName)) return;

            try
            {
                int funcInt = GetSubtotalFunctionCode(funcName);
                if (funcInt == 0)
                {
                    return;
                }

                Excel.Range targetCell = range.Offset[1,0];
                ServiceLocator.Logger.LogDebug($"Applying subtotals in {targetCell.Address} with format {funcFormat}");

                targetCell.NumberFormat = funcFormat;
                string formula = $"=SUBTOTAL({funcInt}, {range.Address})";
                ServiceLocator.Logger.LogDebug($"Sub total formula: {formula}");
                targetCell.Value2 = formula;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Exception in adding subtotals formula");
            }
        }

        private static int GetSubtotalFunctionCode(string funcName)
        {
            if (string.IsNullOrWhiteSpace(funcName)) return 0;

            // mapping of lowercase function names to SUBTOTAL codes
            var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
                        {
                        { "none", 0 },
                        { "average", 101 },
                        { "count", 102 },
                        { "counta", 103 },
                        { "max", 104 },
                        { "min", 105 },
                        { "product", 106 },
                        { "stdev.s", 107 },
                        { "stdev.p", 108 },
                        { "sum", 109 },
                        { "var.s", 110 },
                        { "var.p", 111 }
                        };

            return map.TryGetValue(funcName.Trim(), out var code) ? code : 0;
        }


        private static void ApplySpecificFormat(
            Excel.Range range,
            string format,
            string defaultFormat,
            string exceptionMessageTemplate,
            string noFormatMessage)
        {

            if (!string.IsNullOrEmpty(format))
            {
                try
                {
                    range.NumberFormat = format;
                    ServiceLocator.Logger.LogDebug($"Applying format {format}");
                }
                catch (Exception)
                {
                    range.NumberFormat = defaultFormat;
                    ServiceLocator.Logger.LogDebug(string.Format(exceptionMessageTemplate, format));
                }
            }
            else
            {
                range.NumberFormat = defaultFormat;
                ServiceLocator.Logger.LogDebug(noFormatMessage);
            }
        }

        private Excel.Worksheet PrepareWorksheet(object objStr, Excel.Workbook actWb)
        {
            ServiceLocator.Logger.LogDebug("Getting or creating worksheet for drilldown data.");
            Excel.Worksheet ws;

            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() =>
                      DD_win.SetProcessMessage("Creating or getting worksheet (if exists)..."));

            try
            {
                // Normalize input to string and split by '*'
                var listValues = (objStr?.ToString() ?? string.Empty).Split('*');

                // First token is the sheet name
                string shtName = listValues.Length > 0 ? listValues[0].Trim() : "Sheet1";

                shtName = CommonFunctions.SanitizeSheetName(shtName);

                Dd_token.ThrowIfCancellationRequested();

                // Create or reuse worksheet
                ws = FindWorksheetForDrilldown(actWb, shtName);

                if (ws == null)
                {
                    ws = actWb.Worksheets.Add() as Excel.Worksheet;
                    _createdSheet = ws;
                    ws.Name = shtName;

                    ServiceLocator.Logger.LogDebug($"Created worksheet {ws.Name} for drilldown data.");
                }
                else
                {
                    ServiceLocator.Logger.LogDebug($"Got worksheet {ws.Name} for drilldown data.");

                    // Ensure visibility (Visible is an enum, not bool)
                    if (ws.Visible != Excel.XlSheetVisibility.xlSheetVisible)
                    {
                        ws.Visible = Excel.XlSheetVisibility.xlSheetVisible;
                    }

                    // If there is a table starting with "ORB_DD_", capture its name
                    if (ws.ListObjects != null && ws.ListObjects.Count > 0)
                    {
                        // ListObjects collection is 1-based
                        var lo = ws.ListObjects[1];
                        if (lo != null && lo.Name != null && lo.Name.StartsWith("ORB_DD_", StringComparison.Ordinal))
                        {
                            DD_TableObjname = lo.Name;
                        }
                    }

                    ws.Activate();
                }

                ws.Cells.Clear();
                StoreWorksheetMarker(ws, shtName);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Error in creating/getting excel sheet.");
                ws = null;
            }

            return ws;
        }

        private Excel.Worksheet FindWorksheetForDrilldown(Excel.Workbook actWb, string shtName)
        {
            if (actWb?.Worksheets == null || string.IsNullOrWhiteSpace(shtName))
            {
                return null;
            }

            try
            {
                foreach (Excel.Worksheet worksheet in actWb.Worksheets)
                {
                    if (worksheet == null)
                    {
                        continue;
                    }

                    try
                    {
                        if (string.Equals(worksheet.Name, shtName, StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(GetWorksheetMarkerValue(worksheet), shtName, StringComparison.OrdinalIgnoreCase))
                        {
                            return worksheet;
                        }
                    }
                    catch (Exception ex)
                    {
                        ServiceLocator.Logger.LogException(ex);
                    }
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Error while searching for existing drilldown worksheet.");
            }

            return null;
        }

        private static string GetWorksheetMarkerValue(Excel.Worksheet worksheet)
        {
            try
            {
                // G1, or XEZ5 on sheets written by older builds (OISR-23106).
                foreach (var address in new[] { AppConstants.DrilldownSheetMarkerCellAddress, AppConstants.LegacyDrilldownSheetMarkerCellAddress })
                {
                    var markerCell = worksheet.Range[address];
                    var text = (markerCell?.Value2 ?? markerCell?.Value)?.ToString();
                    if (!string.IsNullOrWhiteSpace(text))
                        return text;
                }
                return string.Empty;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogDebug($"DDDatatoWorksheet.GetWorksheetMarkerValue: failed reading marker cell on sheet '{worksheet?.Name}' (ignored): {ex.Message}");
                return string.Empty;
            }
        }

        private static void StoreWorksheetMarker(Excel.Worksheet worksheet, string sheetName)
        {
            try
            {
                // Sheets from older builds: drop the XEZ5 marker and let Excel shrink the used range (OISR-23106).
                worksheet.Range[AppConstants.LegacyDrilldownSheetMarkerCellAddress].Clear();
                _ = worksheet.UsedRange.Address;

                var markerCell = worksheet.Range[AppConstants.DrilldownSheetMarkerCellAddress];
                markerCell.Value2 = sheetName;
                HideWorksheetMarker(worksheet);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Error storing drilldown worksheet marker.");
            }
        }

        // Marker text in the cell's own fill colour (white when the cell has no fill) so it stays invisible.
        private static void HideWorksheetMarker(Excel.Worksheet worksheet)
        {
            try
            {
                var markerCell = worksheet.Range[AppConstants.DrilldownSheetMarkerCellAddress];
                bool noFill = Convert.ToInt32(markerCell.Interior.ColorIndex) == (int)Excel.XlColorIndex.xlColorIndexNone;
                markerCell.Font.Color = noFill ? ColorTranslator.ToOle(Color.White) : markerCell.Interior.Color;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Error hiding drilldown worksheet marker.");
            }
        }
        private object[,] PrepareDataArray(
            DrillDownQueryData drillsData,
            List<string> displayColumnName,
            List<string> actualColumnName,
            Dictionary<string, string> dataTypeDict)
        {
            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() =>
                DD_win.SetProcessMessage("Preparing data array..."));
            var rowCount = (drillsData?.records?.Length ?? 0) + 1;
            var colCount = displayColumnName.Count;

            var sampleobj = new object[rowCount, colCount];

            try
            {
                var headerArray = FillHeaderRow(sampleobj, displayColumnName);

                Dictionary<string, int> columnIndexMap =
                    BuildColumnIndexMap(actualColumnName, displayColumnName);

                FillDataRows(sampleobj, headerArray, columnIndexMap, drillsData?.records, dataTypeDict);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Error in preparing data for excel sheet transfer.");
                sampleobj = null;
            }

            return sampleobj;
        }
        private static Dictionary<string, int> BuildColumnIndexMap(
                        List<string> actualColumnNames,
                        List<string> displayColumnNames)
        {
            var map = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < displayColumnNames.Count; i++)
            {
                // map display name
                map[displayColumnNames[i]] = i;

                // map actual column name
                if (i < actualColumnNames.Count)
                    map[actualColumnNames[i]] = i;
            }

            return map;
        }
        private string[] FillHeaderRow(
            object[,] sampleobj,
            List<string> displayColumnName)
        {
            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() =>
               DD_win.SetProcessMessage("Creating header rows..."));
            var headerArray = new string[displayColumnName.Count];

            for (int i = 0; i < displayColumnName.Count; i++)
            {
                Dd_token.ThrowIfCancellationRequested();

                var key = displayColumnName[i];
                sampleobj[0, i] = key;
                headerArray[i] = key;
            }

            return headerArray;
        }

        private void FillDataRows(
            object[,] sampleobj,
            string[] headerArray,
            Dictionary<string, int> columnIndexMap,
            Dictionary<string, object>[] records,
            Dictionary<string, string> dataTypeDict)
        {
            if (records == null || records.Length == 0)
            {
                return;
            }

            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() =>
                   DD_win.SetProcessMessage("Filling data rows..."));

            for (int row = 0; row < records.Length; row++)
            {
                Dd_token.ThrowIfCancellationRequested();

                var record = records[row];
                if (record == null)
                {
                    continue;
                }

                foreach (var key in record.Keys)
                {
                    if (!columnIndexMap.TryGetValue(key, out int colIndex))
                        continue;

                    var rawValue = record[key];
                    var rawText = rawValue?.ToString() ?? string.Empty;
                    sampleobj[row + 1, colIndex] =
                        GetCellValue(key, rawText, dataTypeDict);
                }
            }
        }

        private object GetCellValue(
            string key,
            string rawValue,
            Dictionary<string, string> dataTypeDict)
        {
            if (IsDateColumn(key, dataTypeDict))
            {
                return ConvertDateOrFallback(rawValue);
            }

            return ProtectExcelFormulaLikeText(rawValue);
        }

        private static bool IsDateColumn(
            string key,
            Dictionary<string, string> dataTypeDict)
        {
            if (dataTypeDict == null)
            {
                return false;
            }

            return dataTypeDict.TryGetValue(key, out var dt) &&
                   string.Equals(dt, "DATE", StringComparison.OrdinalIgnoreCase);
        }

        private object ConvertDateOrFallback(string rawValue)
        {
            if (string.IsNullOrEmpty(rawValue))
            {
                return rawValue;
            }

            try
            {
                return JavaDateConv(rawValue);
            }
            catch (Exception ex)
            {
                // Conversion failed: keep original
                ServiceLocator.Logger.LogWarn($"DDDatatoWorksheet.ConvertDateOrFallback: failed to convert '{rawValue}' to a date, keeping original value: {ex.Message}");
                return rawValue;
            }
        }

        private static object ProtectExcelFormulaLikeText(object rawValue)
        {
            var text = SafeToString(rawValue);
            var equalsCount = CountEqualsSafely(text, rawValue);

            if (equalsCount > 1)
            {
                // Ensure we write as text for Excel
                return "'" + text;
            }

            return rawValue;
        }

        private static string SafeToString(object value)
        {
            return value?.ToString() ?? string.Empty;
        }

        private static int CountEqualsSafely(string text, object rawValue)
        {
            if (string.IsNullOrWhiteSpace(text) || !text.Contains("="))
            {
                return 0;
            }

            try
            {
                return text.Count(c => c == '=');
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogError(
                    $"There are multiple '=' symbols in string value: {rawValue}. Exception: {ex.Message}");
                return 0;
            }
        }
        private string JavaDateConv(string javaLongStr)
        {
            if (string.IsNullOrWhiteSpace(javaLongStr))
                return string.Empty;

            if (long.TryParse(javaLongStr, out var ms))
                return JavaDateConv(ms);

            // If the value isn't purely numeric, you might want to log or return as-is
            ServiceLocator.Logger.LogException(new FormatException($"Invalid epoch ms: {javaLongStr}"));
            return javaLongStr;
        }

        private bool _dateStepShown;

        private string JavaDateConv(long? javaLong)
        {
            // Null or zero → empty string (same as VB)
            if (javaLong == null || javaLong == 0)
                return string.Empty;

            // Once per drilldown: posting it per value queued 95,508 messages on the progress thread for a 47,754-row
            // journal drilldown, so the window showed steps long after they had finished (OISR-23022).
            if (DD_win != null && !_dateStepShown)
            {
                _dateStepShown = true;
                _ = DD_win.Dispatcher.InvokeAsync(() =>
                  DD_win.SetProcessMessage("Converting java date to excel supported date..."));
            }

            try
            {
                // Epoch (UTC) + milliseconds
                var epochUtc = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc);
                var dateTime = epochUtc.AddMilliseconds(javaLong.Value);

                // Return in "yyyy-MM-dd HH:mm:ss"
                return dateTime.ToString("yyyy-MM-dd HH:mm:ss");
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex);
                // VB returned javaLong (implicitly converted to String); we’ll do the same explicitly.
                return javaLong?.ToString() ?? string.Empty;
            }
        }

        private Dictionary<string, Dictionary<string, object>> ExtractMetadata(
                        DrillDownQueryData drillsData,
                        Dictionary<string, string> dataTypeDict,
                        Dictionary<string, string> formatDict,
                        Dictionary<string,string> subTotalsDict,
                        List<string> actualColumnName,
                        List<string> displayColumnName)
        {
            ServiceLocator.Logger.LogDebug("Extracting meta data started.");

            try
            {
                if (DD_win != null)
                    _ = DD_win.Dispatcher.InvokeAsync(() =>
                       DD_win.SetProcessMessage("Extracting meta data..."));

                _disabledLocalColumns.Clear();
                var metadataSource = ResolveMetadataSource(drillsData);

                // Root cause of "data comes back but nothing writes to Excel" (no error,
                // no log line explaining why) - ported fix from FinalWorkingCode's
                // DDDatatoWorksheet.cs: this used to return here whenever metadataSource
                // was empty, which skipped IncludeMissingRecordKeys below - the ONLY thing
                // that populates displayColumnName/actualColumnName when the server sends
                // no metadata for a drilldown (a real, valid response shape - "metadata":[]
                // with real "records" alongside it, confirmed for journal drilldowns).
                // With those lists left empty, DD_DatetoWorksheet's lastColumn ends up -1
                // and it bails out silently. metadataDict itself is allowed to be empty;
                // what must NOT be skipped is deriving columns from the records' own keys.
                var metadataDict = (metadataSource != null && metadataSource.Length > 0)
                    ? BuildMetadataDictionary(metadataSource)
                    : new Dictionary<string, Dictionary<string, object>>(StringComparer.OrdinalIgnoreCase);

                if (metadataDict.Count > 0)
                {
                    FillColumnAndTypeInfo(metadataDict, dataTypeDict, formatDict, subTotalsDict, actualColumnName, displayColumnName);
                }

                IncludeMissingRecordKeys(drillsData?.records, displayColumnName, actualColumnName);

                return metadataDict;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Error in extracting meta data information.");
                return new Dictionary<string, Dictionary<string, object>>(StringComparer.OrdinalIgnoreCase);
            }
            finally
            {
                ServiceLocator.Logger.LogDebug("Extracting meta data completed.");
            }
        }

        // Ported from GLSense\Drilldowns\DDDatatoWorksheet.cs (FinalWorkingCode): when
        // UserConfig.OverwriteDrilldownMetadata is enabled, prefer the drilldown metadata saved
        // locally via GLDrilldownCustomization's "Save Locally" button
        // (Common\DrilldownMetadataXmlStore.cs) over the server-provided drillsData.metadata for
        // this same drilldown. Falls back to server metadata if no local copy exists (with a
        // warning) or if the preference is off - everything downstream (BuildMetadataDictionary/
        // FillColumnAndTypeInfo) is unchanged either way, since ExtractDrilldownTypeMetadata
        // deserializes into the exact same Dictionary<string, object>[] shape.
        private Dictionary<string, object>[] ResolveMetadataSource(DrillDownQueryData drillsData)
        {
            if (UserConfig.OverwriteDrilldownMetadata)
            {
                var localMetadata = TryGetLocalMetadata(drillsData?.metadata);
                if (localMetadata != null && localMetadata.Length > 0)
                {
                    ServiceLocator.Logger.LogDebug($"DDDatatoWorksheet.ExtractMetadata: using locally saved drilldown metadata (DD_Type={DD_Type}).");
                    return FilterDisabledLocalColumns(localMetadata);
                }
                ServiceLocator.Logger.LogWarn($"DDDatatoWorksheet.ExtractMetadata: 'Overwrite drilldown metadata with locally saved' is enabled, but no local drilldown metadata exists for the selected cube/drilldown type (DD_Type={DD_Type}). Falling back to server-provided metadata.");
            }
            return drillsData?.metadata;
        }

        // Locally saved metadata only: drops entries whose enabledFlag is present and not "Y"
        // (case-insensitive), so those columns aren't written to the drilldown table. An entry
        // with no/empty enabledFlag is kept. Names of dropped entries go into
        // _disabledLocalColumns, unless an enabled entry uses the same name.
        private Dictionary<string, object>[] FilterDisabledLocalColumns(Dictionary<string, object>[] localMetadata)
        {
            var enabled = new List<Dictionary<string, object>>(localMetadata.Length);
            var disabledNames = new List<string>();
            var enabledNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var metaItem in localMetadata)
            {
                if (metaItem == null)
                    continue;

                if (IsExplicitlyDisabled(metaItem))
                {
                    AddMetaName(metaItem, "displayName", disabledNames);
                    AddMetaName(metaItem, "columnName", disabledNames);
                    continue;
                }

                enabled.Add(metaItem);
                AddMetaName(metaItem, "displayName", enabledNames);
                AddMetaName(metaItem, "columnName", enabledNames);
            }

            foreach (var name in disabledNames)
            {
                if (!enabledNames.Contains(name))
                    _disabledLocalColumns.Add(name);
            }

            if (enabled.Count != localMetadata.Length)
            {
                ServiceLocator.Logger.LogDebug($"DDDatatoWorksheet.FilterDisabledLocalColumns: excluded {localMetadata.Length - enabled.Count} disabled column(s) from locally saved metadata (DD_Type={DD_Type}): {string.Join(", ", _disabledLocalColumns)}");
            }

            return enabled.ToArray();
        }

        private static bool IsExplicitlyDisabled(Dictionary<string, object> metaItem)
        {
            if (!metaItem.TryGetValue("enabledFlag", out var flag) || flag == null)
                return false;

            var text = flag.ToString()?.Trim();
            if (string.IsNullOrEmpty(text))
                return false;

            return !string.Equals(text, "Y", StringComparison.OrdinalIgnoreCase);
        }

        private static void AddMetaName(Dictionary<string, object> metaItem, string key, ICollection<string> target)
        {
            if (metaItem.TryGetValue(key, out var value) && value != null)
            {
                var text = value.ToString();
                if (!string.IsNullOrEmpty(text))
                    target.Add(text);
            }
        }

        // Entries for views the server didn't use for this drilldown are dropped (see
        // FilterToServerViews).
        private Dictionary<string, object>[] TryGetLocalMetadata(Dictionary<string, object>[] serverMetadata)
        {
            try
            {
                var cube = AppState.Instance.SelectedCube;
                if (cube == null)
                {
                    ServiceLocator.Logger.LogWarn("DDDatatoWorksheet.TryGetLocalMetadata: no selected cube, cannot look up local metadata.");
                    return null;
                }

                var wb = DD_ExcelApp?.ActiveWorkbook;
                if (wb == null)
                {
                    ServiceLocator.Logger.LogWarn("DDDatatoWorksheet.TryGetLocalMetadata: no active workbook, cannot look up local metadata.");
                    return null;
                }

                var ddEnum = DrilldownHelpers.ParseOrDefault(DD_Type, fallback: DrilldownType.BL);
                string recordsKey = GetLocalMetadataRecordsKey(ddEnum);

                if (!DrilldownMetadataXmlStore.TryRead(wb, cube.CubeId, recordsKey, out string rawJson))
                {
                    return null;
                }

                var localMetadata = DrilldownMetadataXmlStore.ExtractDrilldownTypeMetadata(rawJson, recordsKey);
                return SortByDisplaySequence(FilterToServerViews(localMetadata, serverMetadata));
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "DDDatatoWorksheet.TryGetLocalMetadata");
                return null;
            }
        }

        // The saved drilldown-metadata response is not in display order: the server appends
        // personalized calculation columns after every other column, whatever their
        // displaySequence (OISR-22802). Column order on the sheet follows the metadata order, so
        // sort by displaySequence here. OrderBy is stable, so entries with equal sequences keep
        // their saved order; entries with a missing or non-numeric sequence go last.
        private static Dictionary<string, object>[] SortByDisplaySequence(Dictionary<string, object>[] metadata)
        {
            if (metadata == null || metadata.Length < 2)
                return metadata;

            return metadata
                .OrderBy(m => GetDisplaySequence(m) ?? decimal.MaxValue)
                .ToArray();
        }

        private static decimal? GetDisplaySequence(Dictionary<string, object> metaItem)
        {
            if (metaItem == null || !metaItem.TryGetValue("displaySequence", out var value) || value == null)
                return null;

            return decimal.TryParse(value.ToString(), System.Globalization.NumberStyles.Number,
                System.Globalization.CultureInfo.InvariantCulture, out var sequence)
                ? sequence
                : (decimal?)null;
        }

        // A saved records-key list holds the columns of every view for that type (e.g. BALANCE
        // holds both viewName=BALANCE and viewName=JOURNAL; SUBLEDGER holds one set per
        // RX_GLFLEX_*_V view), and every entry carries the same drilldownType - viewName is the
        // only field that tells them apart. Keeps only the saved entries whose viewName is one
        // the server used for this drilldown (taken from the server's own metadata). If the
        // server sent no viewName at all, there's nothing to match on, so the whole list is
        // kept. A saved entry with no/empty viewName is kept.
        private Dictionary<string, object>[] FilterToServerViews(
            Dictionary<string, object>[] localMetadata,
            Dictionary<string, object>[] serverMetadata)
        {
            if (localMetadata == null || localMetadata.Length == 0)
                return localMetadata;

            var serverViews = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (serverMetadata != null)
            {
                foreach (var metaItem in serverMetadata)
                {
                    var view = GetMetaText(metaItem, "viewName");
                    if (!string.IsNullOrEmpty(view))
                        serverViews.Add(view);
                }
            }

            if (serverViews.Count == 0)
            {
                ServiceLocator.Logger.LogDebug($"DDDatatoWorksheet.FilterToServerViews: server metadata has no viewName, using all {localMetadata.Length} locally saved column(s) (DD_Type={DD_Type}).");
                return localMetadata;
            }

            var matching = new List<Dictionary<string, object>>(localMetadata.Length);

            foreach (var metaItem in localMetadata)
            {
                if (metaItem == null)
                    continue;

                var view = GetMetaText(metaItem, "viewName");
                if (string.IsNullOrEmpty(view) || serverViews.Contains(view))
                    matching.Add(metaItem);
            }

            ServiceLocator.Logger.LogDebug($"DDDatatoWorksheet.FilterToServerViews: kept {matching.Count} of {localMetadata.Length} locally saved column(s) for view(s) {string.Join(", ", serverViews)} (DD_Type={DD_Type}).");

            return matching.ToArray();
        }

        private static string GetMetaText(Dictionary<string, object> metaItem, string key)
        {
            if (metaItem == null || !metaItem.TryGetValue(key, out var value) || value == null)
                return null;

            return value.ToString()?.Trim();
        }

        // DrilldownType -> drilldown-metadata API's "records" key mapping. Kept next to
        // DD_Type/DrilldownHelpers since this is the one place that needs both. "Fourth"
        // records key UNIFIED is only present in the API response for fusion-based cubes (see
        // Common\DrilldownMetadataXmlStore.cs's header comment) - absent otherwise, which
        // ExtractDrilldownTypeMetadata already handles by returning null.
        private static string GetLocalMetadataRecordsKey(DrilldownType ddType)
        {
            return ddType switch
            {
                DrilldownType.BL => "BALANCE",
                DrilldownType.JL => "JOURNAL",
                DrilldownType.SL => "SUBLEDGER",
                DrilldownType.BL_JL => "JOURNAL",
                DrilldownType.BL_SL => "SUBLEDGER",
                DrilldownType.BLDD_SL => "SUBLEDGER",
                DrilldownType.BLDD_UF => "UNIFIED",
                DrilldownType.UF => "UNIFIED",
                DrilldownType.CM => "UNIFIED",
                DrilldownType.JE => "JOURNAL",
                _ => "BALANCE"
            };
        }

        private Dictionary<string, Dictionary<string, object>> BuildMetadataDictionary(IEnumerable<Dictionary<string, object>> metadata)
        {
            var metadataDict = new Dictionary<string, Dictionary<string, object>>(StringComparer.OrdinalIgnoreCase);

            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() =>
                DD_win.SetProcessMessage("Building metadata dictionary..."));

            foreach (var metaItem in metadata)
            {
                if (metaItem == null)
                    continue;

                if (!metaItem.TryGetValue("displayName", out var displayName))
                    continue;

                if (string.IsNullOrEmpty(displayName.ToString()))
                    continue;

                metadataDict[displayName.ToString()] = metaItem;
            }

            return metadataDict;
        }
        private void FillColumnAndTypeInfo(
                Dictionary<string, Dictionary<string, object>> metadataDict,
                Dictionary<string, string> dataTypeDict,
                Dictionary<string, string> formatDict,
                Dictionary<string, string> subTotalsDict,
                List<string> actualColumnName,
                List<string> displayColumnName)
        {
            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() =>
                DD_win.SetProcessMessage("Extracting columns and its data types..."));

            foreach (var kvp in metadataDict)
            {
                var header = kvp.Key;
                var metaItem = kvp.Value;

                AddIfNotEmpty(metaItem, "displayName", displayColumnName);
                AddIfNotEmpty(metaItem, "columnName", actualColumnName);
                AddIfNotEmptyToDict(metaItem, "dataType", dataTypeDict, header);
                AddIfNotEmptyToDict(metaItem, "format", formatDict, header);
                AddIfNotEmptyToDict(metaItem, "subtotalFunction", subTotalsDict, actualColumnName[actualColumnName.Count-1]);
            }
        }

        private void IncludeMissingRecordKeys(
            IEnumerable<Dictionary<string, object>> records,
            List<string> displayColumnName,
            List<string> actualColumnName)
        {
            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() =>
                 DD_win.SetProcessMessage("Adding missing records..."));

            if (records == null)
                return;

            foreach (var record in records)
            {
                Dd_token.ThrowIfCancellationRequested();

                if (record == null)
                    continue;

                foreach (var key in record.Keys)
                {
                    Dd_token.ThrowIfCancellationRequested();

                    if (displayColumnName.Contains(key))
                        continue;

                    // Column disabled in the locally saved metadata - don't bring it back.
                    if (_disabledLocalColumns.Contains(key))
                        continue;

                    displayColumnName.Add(key);
                    actualColumnName.Add(key);
                }
            }
        }

        private void AddIfNotEmpty(
            Dictionary<string, object> metaItem,
            string key,
            List<string> targetList)
        {
            if (metaItem.TryGetValue(key, out var value) && !string.IsNullOrEmpty(value.ToString()))
            {
                Dd_token.ThrowIfCancellationRequested();

                targetList.Add(value.ToString());
            }
        }

        private static void AddIfNotEmptyToDict(
            Dictionary<string, object> metaItem,
            string key,
            Dictionary<string, string> targetDict,
            string dictKey)
        {
            if (metaItem.TryGetValue(key, out var value) && !string.IsNullOrEmpty(value.ToString()))
            {
                targetDict[dictKey] = value.ToString();
            }
        }

        private void HandleNoRecords(string DDType, string msg = "No records found.")
        {
            var ddEnum = DrilldownHelpers.ParseOrDefault(DDType, fallback: DrilldownType.BL);


            // Get display name from metadata (reads Description attribute)
            var title = DrilldownMetadata.GetDisplay(ddEnum);

            if (DD_win != null)
                _ = DD_win.Dispatcher.InvokeAsync(() => DD_win.RequestClose());
            CommonFunctions.GLSenseMessage(
                $"{title}{Environment.NewLine}{msg}",
                MessageBoxImage.Error,
                MessageBoxButton.OK);
        }

        private DrillDownQueryData TryDeserializeDrillData(object drillvalues)
        {
            string json = string.Empty;
            try
            {
                if (drillvalues == null)
                    return null;

                Dd_token.ThrowIfCancellationRequested();

                // Case 0 (OISR-22830): already deserialized by the caller (the Process screen
                // parses large outputs from a file on a worker thread) → use as is.
                if (drillvalues is DrillDownQueryData ready)
                    return ready;

                // Case 1: Already a string → use directly
                if (drillvalues is string s)
                {
                    json = s;
                }
                // Case 2: JsonNode (from previous System.Text.Json parsing) → serialize to string
                else if (drillvalues is JsonNode node)
                {
                    json = node.ToJsonString(new JsonSerializerOptions { WriteIndented = false });
                }
                // Case 3: JsonElement (e.g., from JsonDocument) → get raw text
                else if (drillvalues is JsonElement element)
                {
                    json = element.GetRawText();
                }
                // Fallback: ToString() — in case it's some other object containing JSON
                else
                {
                    json = drillvalues.ToString() ?? string.Empty;
                }

                if (string.IsNullOrWhiteSpace(json))
                    return null;

                // Deserialize using System.Text.Json
                return JsonSerializer.Deserialize<DrillDownQueryData>(json, JsonGlobals.Options);
            }
            catch (JsonException jsonEx)
            {
                ServiceLocator.Logger.LogException(jsonEx, "Invalid JSON format for drilldown data");
                ServiceLocator.Logger.LogRawJson("DDDatatoWorksheet.DeserializeDrillValues", json);
                return null;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger.LogException(ex, "Error deserializing drilldown data");
                ServiceLocator.Logger.LogRawJson("DDDatatoWorksheet.DeserializeDrillValues", json);
                return null;
            }
        }

    }

    // OISR-22830: low-memory form of the drilldown JSON, used for Process-screen downloads.
    // Each record keeps only the text of each value - exactly what JsonElement.ToString() gives,
    // which is all DDDatatoWorksheet uses (FillDataRows: rawValue?.ToString()) - instead of a
    // boxed JsonElement per value. Column names are interned, since every record repeats them.
    // For process 2348724 (273,117 records x 95 columns) the per-value JsonElements were most of
    // the ~8.6 GB peak.
    [JsonConverter(typeof(TextRecordConverter))]
    public sealed class TextRecord : Dictionary<string, object>
    {
    }

    public sealed class TextRecordConverter : JsonConverter<TextRecord>
    {
        public override TextRecord Read(ref Utf8JsonReader reader, Type typeToConvert, JsonSerializerOptions options)
        {
            if (reader.TokenType == JsonTokenType.Null)
                return null;
            if (reader.TokenType != JsonTokenType.StartObject)
                throw new JsonException("Expected a drilldown record object.");

            var record = new TextRecord();
            while (reader.Read())
            {
                if (reader.TokenType == JsonTokenType.EndObject)
                    return record;

                string key = string.Intern(reader.GetString() ?? string.Empty);
                reader.Read();
                record[key] = ReadValueText(ref reader);
            }

            throw new JsonException("Unexpected end of a drilldown record.");
        }

        // Same text as JsonElement.ToString() for each kind of value. A JSON null becomes "",
        // which is what FillDataRows already wrote for a null value (rawValue?.ToString() ?? "").
        internal static string ReadValueText(ref Utf8JsonReader reader)
        {
            switch (reader.TokenType)
            {
                case JsonTokenType.String:
                    return reader.GetString();
                case JsonTokenType.Number:
                    return Encoding.UTF8.GetString(reader.HasValueSequence ? reader.ValueSequence.ToArray() : reader.ValueSpan.ToArray());
                case JsonTokenType.True:
                    return bool.TrueString;
                case JsonTokenType.False:
                    return bool.FalseString;
                case JsonTokenType.Null:
                    return string.Empty;
                default:
                    using (var doc = JsonDocument.ParseValue(ref reader))
                        return doc.RootElement.GetRawText();
            }
        }

        public override void Write(Utf8JsonWriter writer, TextRecord value, JsonSerializerOptions options)
        {
            throw new NotSupportedException();
        }
    }

    public sealed class StreamedDrillDownData
    {
        public TextRecord[] records { get; set; }
        public Dictionary<string, object>[] metadata { get; set; }
        public string status { get; set; }
        public string msg { get; set; }

        public DrillDownQueryData ToQueryData() =>
            new DrillDownQueryData { records = records, metadata = metadata, status = status, msg = msg };
    }

    public class DrillDownQueryData
    {
        public Dictionary<string, object>[] records { get; set; }
        public Dictionary<string, object>[] metadata { get; set; }
        public string status { get; set; }
        public string msg { get; set; }
    }
}
