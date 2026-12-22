// BalanceDtoModel.cs in GLSense.Addin.Core
// Port of GLSense\Models\BalanceDtoModel.cs (FinalWorkingCode) for Group E (Drilldowns).
// Builds the REST payload (BalanceDto/Balances/Segment/SegmentValue) DD_BL.cs sends to
// the balance-drilldown/balance-journal-drilldown/balance-subledger-drilldown/
// total-drilldown endpoints, from the GLSense_GetBalance(...) formula(s) found in a
// selected Excel range.
//
// Re-pointed vs. the original (logic unchanged):
//   - GLSense.Helpers/.Repositories/.Utilities -> GLSense.Addin.Core.* equivalents.
//   - GLSense.Service.ServiceLocator.SegmentDataService -> Services.DataServiceLocator.
//     SegmentDataService (Group C's data-service layer; DataServiceLocator is `internal`
//     but this file lives in the same GLSense.Addin.Core assembly, so it's visible here).
//   - LogUtility.* (static) -> ServiceLocator.Logger?.*.
//   - repo.GetActivities/repo.GetEncumbrances: previously deferred to a stale "Group H"
//     note on DataRepository.cs - both are now ported there (Group E), returning
//     Models.ActivityModel / Models.EncumbranceModel respectively (see
//     Models\PeriodModels.cs) instead of the old ViewModels.GLConfiguratorViewModel.
//     ActivityModel nested type (that ViewModel itself is still unported Group H
//     territory).
//   - AppState.Instance.* already resolves directly (no namespace change - AppState.cs
//     lives at the GLSense.Addin.Core root in this project too).
using GLSense.Addin.Core.Helpers;
using GLSense.Addin.Core.Infrastructure;
using GLSense.Addin.Core.Repositories;
using GLSense.Addin.Core.Services;
using GLSense.Addin.Core.Utilities;
using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Excel = Microsoft.Office.Interop.Excel;

namespace GLSense.Addin.Core.Models
{
    public class BalanceDto
    {
        public Balances[] balanceDtos { get; set; }

        internal static string NormalizeStrings(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return string.Empty;

            // OISR-22901: the value is used as given. No Regex.Unescape (it turned "100\200" into "100" and threw on "A\B"),
            // and an apostrophe is part of the value ("'118"); only whitespace and surrounding double quotes are removed.
            var trimmed = s.Trim().Trim('"', '“', '”');

            return trimmed;
        }

        public static object CreateBalanceDto(string cellAddress)
        {
            ServiceLocator.Logger?.LogDebug($"BalanceDto.CreateBalanceDto started. CellAddress={cellAddress}");
            try
            {
                var allBalances = ExtractBalancesFromExcelRange(cellAddress);
                ServiceLocator.Logger?.LogDebug($"BalanceDto.CreateBalanceDto: extracted {allBalances?.Count ?? 0} balance(s) from CellAddress={cellAddress}");
                var dto = CreateBalanceDtoFromBalances(allBalances);
                if (dto == null)
                {
                    ServiceLocator.Logger?.LogDebug($"BalanceDto.CreateBalanceDto: no GLSense_GetBalance balances found for CellAddress={cellAddress}");
                }
                return dto;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "Error creating BalanceDto from Excel range");
                return null;
            }
        }

        private static List<Balances> ExtractBalancesFromExcelRange(string cellAddress)
        {
            var formulaCells = GetExcelRangeFromAddress(cellAddress);
            if (formulaCells == null || formulaCells.Count == 0)
                return new List<Balances>();

            return ProcessAllAreasInRange(formulaCells);
        }

        private static Excel.Range GetExcelRangeFromAddress(string cellAddress)
        {
            var result = ExcelExternalRef.ResolveRangeWithContext(cellAddress);
            return result?.Range;
        }

        private static List<Balances> ProcessAllAreasInRange(Excel.Range range)
        {
            var allBalances = new List<Balances>();
            var areas = range.Areas;

            for (int areaIndex = 1; areaIndex <= areas.Count; areaIndex++)
            {
                Excel.Range area = areas[areaIndex];
                ProcessSingleArea(area, allBalances);
            }

            return allBalances;
        }

        private static void ProcessSingleArea(Excel.Range area, List<Balances> allBalances)
        {
            object rawFormula = area.Formula;

            if (rawFormula is object[,] formulasArray)
            {
                ProcessMultiCellArea(area, formulasArray, allBalances);
            }
            else
            {
                ProcessSingleCellArea(area, rawFormula?.ToString(), allBalances);
            }
        }

        private static void ProcessMultiCellArea(Excel.Range area, object[,] formulasArray, List<Balances> allBalances)
        {
            int rows = formulasArray.GetLength(0);
            int cols = formulasArray.GetLength(1);

            for (int row = 1; row <= rows; row++)
            {
                for (int col = 1; col <= cols; col++)
                {
                    string formula = formulasArray[row, col]?.ToString();
                    if (ShouldProcessFormula(formula))
                    {
                        ProcessFormulaCell(area, row, col, formula, allBalances);
                    }
                }
            }
        }

        private static void ProcessSingleCellArea(Excel.Range area, string formula, List<Balances> allBalances)
        {
            if (ShouldProcessFormula(formula))
            {
                ProcessCellFormula(area, formula, allBalances);
            }
        }

        private static void ProcessFormulaCell(Excel.Range area, int row, int col, string formula, List<Balances> allBalances)
        {
            Excel.Range cell = (Excel.Range)area.Cells[row, col];
            ProcessCellFormula(cell, formula, allBalances);
        }

        private static bool ShouldProcessFormula(string formula)
        {
            const string targetFunction = AppConstants.glBal;

            return !string.IsNullOrWhiteSpace(formula) &&
                   formula.IndexOf(targetFunction, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static object CreateBalanceDtoFromBalances(List<Balances> balances)
        {
            if (balances.Count == 0)
                return null;

            return new BalanceDto { balanceDtos = balances.ToArray() };
        }

        private static void ProcessCellFormula(Excel.Range cell, string formula, List<Balances> allBalances)
        {
            try
            {
                ProcessFormulaInternal(cell, formula, allBalances);
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, $"Failed processing cell {cell?.Address[true, true, Excel.XlReferenceStyle.xlA1, false]}");
            }
        }

        private static void ProcessFormulaInternal(Excel.Range cell, string formula, List<Balances> allBalances)
        {
            int functionCount = CommonFunctions.GetBalancesCountInCells(formula);

            switch (functionCount)
            {
                case 0:
                    // Shouldn't happen because we already filtered on IndexOf, do nothing.
                    break;

                case 1:
                    ProcessSingleBalanceFunction(cell, formula, allBalances);
                    break;

                default: // > 1
                    ProcessMultipleBalanceFunctions(cell, formula, allBalances);
                    break;
            }
        }

        private static void ProcessSingleBalanceFunction(Excel.Range cell, string formula, List<Balances> allBalances)
        {
            var funcValues = CommonFunctions.FormulaValues(formula);
            if (!HasSufficientParameters(funcValues, cell))
                return;

            AddBalanceFromParameters(cell, funcValues, allBalances, formula);
        }

        private static void ProcessMultipleBalanceFunctions(Excel.Range cell, string formula, List<Balances> allBalances)
        {
            var functionFormulas = CommonFunctions.MultiFormulaValues(formula, "Functions");
            if (functionFormulas == null || functionFormulas.Count == 0)
                return;

            foreach (var singleFunction in functionFormulas)
            {
                ProcessSingleFunctionInMultiFormula(cell, singleFunction, allBalances);
            }
        }

        private static void ProcessSingleFunctionInMultiFormula(Excel.Range cell, string functionFormula, List<Balances> allBalances)
        {
            var funcValues = CommonFunctions.MultiFormulaValues(functionFormula, "Arguments_WithValues");
            if (funcValues == null)
                return;

            AddBalanceFromParameters(cell, funcValues, allBalances, functionFormula);
        }

        private static bool HasSufficientParameters(List<string> funcValues, Excel.Range cell)
        {
            const int minimumRequiredParameters = 11;

            if (funcValues != null && funcValues.Count >= minimumRequiredParameters)
                return true;

            LogInsufficientParametersError(cell);
            return false;
        }

        private static void AddBalanceFromParameters(Excel.Range cell, List<string> parameters, List<Balances> allBalances, string functionFormula)
        {
            var cellAddress = GetR1C1Address(cell);
            var result = CreateFromXllParameters(cellAddress, parameters, EvaluateJournalLineAttributeFilter(cell, functionFormula));

            if (result is Balances balance)
            {
                allBalances.Add(balance);
            }
        }

        // OISR-23074: the filter argument can be a quoted text, a bare reference or a "..."&$B$2&"..." concatenation.
        // The formula parser reads "|" and "$" as reference syntax, so let Excel evaluate the argument as written,
        // in the cell's own sheet. "" = no filter (also for a value that does not start with ATTRIBUTE).
        private static string EvaluateJournalLineAttributeFilter(Excel.Range cell, string functionFormula)
        {
            try
            {
                var rawArgs = ClsFormulaParser.ExtractArguments(functionFormula ?? string.Empty);
                if (rawArgs.Count <= 12)
                    return string.Empty;

                string rawArg = rawArgs[rawArgs.Count - 1];
                if (string.IsNullOrWhiteSpace(rawArg) || rawArg.Trim() == "\"\"")
                    return string.Empty;

                Excel.Worksheet sheet = cell.Worksheet;
                object value = sheet.Evaluate(rawArg);
                string text = value as string ?? string.Empty;
                return JournalLineAttributeFilter.IsFilter(text) ? text.Trim() : string.Empty;
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "BalanceDto.EvaluateJournalLineAttributeFilter");
                return string.Empty;
            }
        }

        private static string GetR1C1Address(Excel.Range cell)
        {
            return cell.Address[true, true, Excel.XlReferenceStyle.xlR1C1, false];
        }

        private static string GetA1Address(Excel.Range cell)
        {
            return cell.Address[true, true, Excel.XlReferenceStyle.xlA1, false];
        }

        private static void LogInsufficientParametersError(Excel.Range cell)
        {
            ServiceLocator.Logger?.LogError(
                $"Insufficient parameters in GLSense_GetBalance formula at {GetA1Address(cell)}");
        }

        public static object CreateFromXllParameters(string cellRef, List<string> args, string filterOverride = null)
        {
            // Bulk refresh builds one DTO per balance inside BeginBatchLookupCache: skip the per-call line there
            // (it logs the counts and any failure itself); single-cell refresh keeps it.
            if (_batchLookups == null)
                ServiceLocator.Logger?.LogDebug($"BalanceDto.CreateFromXllParameters started. CellRef={cellRef}, ArgCount={args?.Count ?? 0}");
            string periodName = NormalizeStrings(args[3]);

            var normalizedBT = NormalizeStrings(args[4]);

            if (new HashSet<string>(StringComparer.OrdinalIgnoreCase)
                { "CTD", "JED", "JEDP", "JEDU" }.Contains(normalizedBT))
            {
                periodName = ResolveCtdPeriodName(args[3]);
            }

            // First standard parameters
            var balance = new Balances
            {
                excelCell = NormalizeStrings(cellRef),
                cellSign = NormalizeStrings(args[0]),
                periodName = periodName,
                balanceType = NormalizeStrings(args[4]),
                currencyCode = NormalizeStrings(args[5]),
                translatedFlag = NormalizeStrings(args[6]),
                actualFlag = NormalizeStrings(args[7]),
                jeSourceName = NormalizeStrings(args[9]),
                jeCategoryName = NormalizeStrings(args[10])
            };

            //Ledger ID List - handle multiple ledger IDs separated by commas
            string ledgerName = args[1];

            var ledgerRecord = AppState.Instance.SelectedCube.Ledgers;

            long ledgerId = 0;
            var matchedLedgerForCurrency = default(LedgerRecord);

            if (ledgerRecord == null || ledgerRecord.Count == 0)
            {
                ServiceLocator.Logger?.LogDebug($"BalanceDto.CreateFromXllParameters: no ledgers on selected cube - ledgerIdList set to null. CellRef={cellRef}");
                balance.ledgerIdList = null;
            }
            else
            {
                string ldgerNameNormalized = NormalizeStrings(ledgerName);
                var ledgerNames = ldgerNameNormalized.ToString().Split(';').Select(name => name.Trim());
                var matchingLedgers = ledgerRecord.Where(l => ledgerNames.Contains(l.LedgerName));
                if (!matchingLedgers.Any())
                {
                    ServiceLocator.Logger?.LogWarn($"BalanceDto.CreateFromXllParameters: no matching ledger(s) found for LedgerName='{ledgerName}'. CellRef={cellRef}");
                }
                balance.ledgerIdList = matchingLedgers.Any()
                                        ? matchingLedgers.Select(l => (object)l.LedgerId).ToArray()
                                        : null;

                balance.coaid = matchingLedgers.FirstOrDefault()?.Coaid.ToString(); // Safe null check with ?.
                ledgerId = matchingLedgers.FirstOrDefault()?.LedgerId ?? 0; // Default to 0 if no match
                // Any one of the formula's own matched ledger(s) works here - ledgers named
                // together in the same formula call share the same currency-code comparison
                // outcome for this check.
                matchedLedgerForCurrency = matchingLedgers.FirstOrDefault();
            }

            // isFunctionalCurrency must be derived from the ledger(s) named in this formula's
            // own parameters (matchedLedgerForCurrency, resolved above from args[1]) - NOT
            // from whatever ledger happens to be selected in the ribbon dropdown
            // (AppState.Instance.SelectedLedger). The ribbon selection has no relationship to
            // which ledger(s) this particular formula call is actually evaluating.
            if (matchedLedgerForCurrency != null)
            {
                balance.isFunctionalCurrency = matchedLedgerForCurrency.CurrencyCode == balance.currencyCode;
            }
            else
            {
                balance.isFunctionalCurrency = true; // Default to true if no matching ledger found
            }

            // OISR-23237: no matched ledger -> nothing to load (ledger-setup-data?ledgerId=0 only fails on the server).
            if (ledgerId != 0)
            BatchMemo($"ensure|{AppState.Instance.SelectedCube.CubeId}|{ledgerId}", () =>
            {
                EnsureLedgerDataLoaded(AppState.Instance.SelectedCube.CubeId, ledgerId);
                return true;
            });

            //Safer converter for Activity type if short form used manually
            string Activity = NormalizeStrings(args[2]);

            if (!string.IsNullOrEmpty(Activity))
            {
                var activities = BatchMemo($"act|{AppState.Instance.SelectedCube.CubeId}|{AppState.Instance.SelectedLedger.LedgerId}",
                    () => new DataRepository().GetActivities(AppState.Instance.SelectedCube.CubeId, AppState.Instance.SelectedLedger.LedgerId));

                var matchedActivity = activities.FirstOrDefault(a =>
                    string.Equals(a.DisplayName, Activity, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(a.ShortName, Activity, StringComparison.OrdinalIgnoreCase));

                if (matchedActivity != null)
                {
                    balance.activity = matchedActivity.ShortName; // Always return ShortName
                }
                else
                {
                    ServiceLocator.Logger?.LogDebug($"BalanceDto.CreateFromXllParameters: activity '{Activity}' did not match any known activity for CubeId={AppState.Instance.SelectedCube.CubeId} - using raw value. CellRef={cellRef}");
                    balance.activity = NormalizeStrings(args[2]);
                }
            }
            else
            {
                balance.activity = NormalizeStrings(args[2]);
            }

            string ActualFlag = NormalizeStrings(args[7]);

            string budEncum = string.Empty;

            if (ActualFlag == "BUDGET" || ActualFlag == "B")
            {
                budEncum = NormalizeStrings(args[8]); // Budget Name
                balance.budgetName = budEncum;
                balance.encumbranceName = string.Empty;
            }
            else if (ActualFlag == "ENCUMBRANCE" || ActualFlag == "E" || ActualFlag == "ACTUAL+ENCUMBRANCE" || ActualFlag == "A+E")
            {
                budEncum = NormalizeStrings(args[8]); // Encumbrance Name
                balance.encumbranceName = budEncum;

                if (ledgerId != 0 && !string.IsNullOrEmpty(budEncum))
                {
                    var encumbrances = BatchMemo($"enc|{AppState.Instance.SelectedCube.CubeId}|{ledgerId}",
                        () => new DataRepository().GetEncumbrances(AppState.Instance.SelectedCube.CubeId, ledgerId));

                    var encumbranceNames = budEncum
                        .Split(';')
                        .Select(e => NormalizeStrings(e))
                        .Where(e => !string.IsNullOrWhiteSpace(e))
                        .ToList();

                    var encumbranceIds = new List<object>();

                    foreach (var encName in encumbranceNames)
                    {
                        var matchedEncumbrance = encumbrances.FirstOrDefault(e =>
                            string.Equals(e.EncumbranceType, encName, StringComparison.OrdinalIgnoreCase));
                        if (matchedEncumbrance != null)
                        {
                            encumbranceIds.Add(matchedEncumbrance.EncumbranceTypeId);
                        }
                        else
                        {
                            ServiceLocator.Logger?.LogWarn($"BalanceDto.CreateFromXllParameters: encumbrance '{encName}' did not match any known encumbrance type for CubeId={AppState.Instance.SelectedCube.CubeId}, LedgerId={ledgerId}. CellRef={cellRef}");
                        }
                    }

                    balance.encumbranceTypeIdList = encumbranceIds.Count > 0 ? encumbranceIds.ToArray() : null;
                }

                balance.budgetName = string.Empty;
            }

            // Process segments
            var processedSegments = ProcessSegments(args.Skip(11).ToArray(), ledgerName);
            balance.segments = processedSegments.Count > 0 ? processedSegments.ToArray() : null;

            // OISR-23074: journal line attribute filter (argument after the segments). The server reads it only from the
            // formula text, so a filtered balance carries inputFormula (filter resolved, last argument).
            string filter = filterOverride ?? JournalLineAttributeFilter.FindInArguments(args);
            if (!string.IsNullOrWhiteSpace(filter))
            {
                balance.inputFormula = JournalLineAttributeFilter.BuildInputFormula(args, filter);
                if (_batchLookups == null)
                    ServiceLocator.Logger?.LogDebug($"BalanceDto.CreateFromXllParameters: journal line attribute filter '{filter}' for {cellRef}");
            }

            return balance;
        }

        internal static void EnsureLedgerDataLoaded(long cubeId, long ledgerId)
        {
            ServiceLocator.Logger?.LogDebug($"BalanceDto.EnsureLedgerDataLoaded: CubeId={cubeId}, LedgerId={ledgerId}");
            try
            {
                if (!AppState.Instance.IsLoginCompleted || AppState.Instance.SelectedCube == null)
                {
                    ServiceLocator.Logger?.LogDebug("BalanceDto.EnsureLedgerDataLoaded: login not completed or no cube selected - skipping.");
                    return;
                }

                if (DataRepository.GetTableItemsCount(cubeId, ledgerId, "SEGMENTS") > 0)
                {
                    ServiceLocator.Logger?.LogDebug($"BalanceDto.EnsureLedgerDataLoaded: SEGMENTS already populated for CubeId={cubeId}, LedgerId={ledgerId} - skipping remote fetch.");
                    return;
                }

                ServiceLocator.Logger?.LogDebug($"BalanceDto.EnsureLedgerDataLoaded: fetching ledger setup data for CubeId={cubeId}, LedgerId={ledgerId}.");
                using var ctsHelper = new CancellationHelper();
                // OISR-23022: run the fetch on the thread pool. Blocking the calling thread directly deadlocked when that
                // thread was Excel's (Balances drilldown): the call's continuations were posted back to the blocked thread,
                // so the response was never processed and the 5-minute timeout never fired - the drilldown waited 13+
                // minutes on the ledger-setup-data the cube window loads in 0.7 s. Same pattern as LoadSegmentValues.
                var token = ctsHelper.GetToken();
                Task.Run(() => CommonFunctions.FillResponsibilitiesAsync(ledgerId, cubeId, token))
                    .GetAwaiter()
                    .GetResult();
            }
            catch (OperationCanceledException)
            {
                ServiceLocator.Logger?.LogError("Ledger data loading was cancelled by the user.");
            }
            catch (Exception ex)
            {
                // Already logged inside CommonFunctions.FillResponsibilitiesAsync before rethrow - add a
                // correlating breadcrumb here (not a full LogException dump, to avoid double-logging).
                ServiceLocator.Logger?.LogDebug($"BalanceDto.EnsureLedgerDataLoaded: swallowing exception already logged upstream by FillResponsibilitiesAsync. CubeId={cubeId}, LedgerId={ledgerId}, Message={ex.Message}");
            }
        }

        private static string ResolveCtdPeriodName(string rawPeriodName)
        {
            if (string.IsNullOrWhiteSpace(rawPeriodName))
                return string.Empty;

            var parts = rawPeriodName.Split(new[] { "~" }, StringSplitOptions.None)
                .Select(part => ResolvePeriodToken(part))
                .Where(part => !string.IsNullOrWhiteSpace(part))
                .ToArray();

            return parts.Length > 0 ? string.Join("~", parts) : ResolvePeriodToken(rawPeriodName);
        }

        private static string ResolvePeriodToken(string token)
        {
            var cleanToken = NormalizeStrings(token);
            if (string.IsNullOrWhiteSpace(cleanToken))
                return string.Empty;

            return cleanToken.Replace("\"", string.Empty)
                             .Replace("“", string.Empty)
                             .Replace("”", string.Empty)
                             .Trim();
        }

        private static List<Segment> ProcessSegments(string[] segVals, string ledgerName)
        {
            var segments = new List<Segment>();
            var segmentValues = LoadSegmentValues(ledgerName);
            var segmentModels = LoadSegments(ledgerName);

            if (segmentModels == null || segmentModels.Count == 0 || segmentValues == null || segmentValues.Count == 0)
                return segments;

            var distinctAppCols = segmentModels
                .Select(s => s.ApplicationColumnName)
                .Distinct()
                .ToList();

            if (distinctAppCols.Count == 0)
                return segments;

            var segmentsToProcess = GetSegmentsToProcess(segVals, distinctAppCols.Count);

            ProcessSegmentsBasedOnFirstValue(segVals, distinctAppCols, segmentValues, segments, segmentsToProcess);

            return segments;
        }

        private static int GetSegmentsToProcess(string[] segVals, int distinctAppColCount)
        {
            return Math.Min(distinctAppColCount, segVals.Length);
        }

        private static void ProcessSegmentsBasedOnFirstValue(string[] segVals, List<string> distinctAppCols,
                ObservableCollection<SegmentValueModel> segmentValues, List<Segment> segments, int segmentsToProcess)
        {
            var firstSegValue = segVals.FirstOrDefault();

            if (ShouldProcessAsCombinedSegments(firstSegValue))
            {
                // A combination string carries every segment in one argument, so the argument count doesn't limit it.
                ProcessCombinedSegments(firstSegValue, distinctAppCols, segmentValues, segments, distinctAppCols.Count);
            }
            else
            {
                ProcessIndividualSegments(segVals, distinctAppCols, segmentValues, segments, segmentsToProcess);
            }
        }

        private static bool ShouldProcessAsCombinedSegments(string segValue)
        {
            return !string.IsNullOrWhiteSpace(segValue) && segValue.Contains(";");
        }

        private static void ProcessCombinedSegments(string combinedValue, List<string> distinctAppCols,
            ObservableCollection<SegmentValueModel> segmentValues, List<Segment> segments, int segmentsToProcess)
        {
            var segmentParts = combinedValue.Split(';');
            var partsToProcess = Math.Min(segmentParts.Length, segmentsToProcess);

            for (int i = 0; i < partsToProcess; i++)
            {
                ProcessSegmentPart(segmentParts[i], i, distinctAppCols, segmentValues, segments);
            }
        }

        private static void ProcessIndividualSegments(string[] segVals, List<string> distinctAppCols,
    ObservableCollection<SegmentValueModel> segmentValues, List<Segment> segments, int segmentsToProcess)
        {
            for (int i = 0; i < segmentsToProcess; i++)
            {
                ProcessSegmentPart(segVals[i], i, distinctAppCols, segmentValues, segments);
            }
        }

        private static void ProcessSegmentPart(string segValue, int index, List<string> distinctAppCols,
    ObservableCollection<SegmentValueModel> segmentValues, List<Segment> segments)
        {
            if (string.IsNullOrEmpty(segValue))
                return;

            var segName = GetSegmentName(index, distinctAppCols);
            var segSetId = GetSegmentValueSetId(segName, segmentValues);

            var segment = CreateSegment(segValue, index, segmentValues, segSetId, segName);
            if (segment != null)
            {
                segments.Add(segment);
            }
        }

        private static string GetSegmentName(int index, List<string> distinctAppCols)
        {
            if (index < 0 || index >= distinctAppCols.Count)
                return string.Empty;

            return distinctAppCols[index];
        }

        private static long GetSegmentValueSetId(string segName, ObservableCollection<SegmentValueModel> segmentValues)
        {
            var segmentValue = segmentValues.FirstOrDefault(s => s.ApplicationColumnName == segName);
            return segmentValue?.SegmentValueSetId ?? 0;
        }

        private static Segment CreateSegment(string segmentValue, int segmentIndex, ObservableCollection<SegmentValueModel> segValues, long segSetId, string segName)
        {
            if (string.IsNullOrEmpty(NormalizeStrings(segmentValue))) return null;

            return new Segment
            {
                segmentValueSetId = segSetId,
                segmentNumber = segmentIndex + 1,
                segmentValues = CreateSegmentValues(segmentValue, segValues, segName).ToArray()
            };
        }

        private static List<SegmentValue> CreateSegmentValues(string value, ObservableCollection<SegmentValueModel> segValues, string segName)
        {
            var segmentValues = new List<SegmentValue>();

            if (string.IsNullOrEmpty(value))
                return segmentValues;

            foreach (var item in value.Split(','))
            {
                var segmentValue = CreateSingleSegmentValue(item, segValues, segName);
                if (segmentValue != null)
                {
                    segmentValues.Add(segmentValue);
                }
            }

            return segmentValues;
        }

        private static SegmentValue CreateSingleSegmentValue(string item, ObservableCollection<SegmentValueModel> segValues, string segName)
        {
            var raw = NormalizeStrings(item);
            if (string.IsNullOrEmpty(raw))
                return null;

            if (raw.Contains("%"))
            {
                return CreateLikeSegmentValue(StripTrailingMarker(raw));
            }

            // "|" (BETWEEN/NOTBETWEEN) is checked on the un-marker-stripped value - each
            // side of the pipe is its own independently-markable/prefixable value (see
            // SegmentSelectorViewModel.GetEffectiveValue, invoked separately per bound
            // when a range is built), so CreateRangeSegmentValue strips "--" and each
            // bound's own trailing "~" itself. Stripping a marker from the combined
            // "X|Y" string here first would only ever catch one on the right-hand bound
            // (whichever character happens to be last overall) and silently miss one on
            // the left-hand bound, since that sits in the middle of the whole string.
            if (raw.Contains("|"))
            {
                return CreateRangeSegmentValue(raw);
            }

            // A trailing "~" is GLSense's own "this value was modified" marker
            // (appended in SegmentSelectorViewModel.GetEffectiveValue) - never a
            // leading or embedded one. Real segment codes can legitimately start with
            // or contain "~" (e.g. "~GTS"), so only a trailing occurrence is ever
            // stripped here, unlike the old Replace("~", "") which silently corrupted
            // "~GTS" into "GTS" (and "~GTS~" - marked - into "GTS" instead of "~GTS").
            // The marker means the user unticked the Summary checkbox on a summary
            // account (SegmentValueModel.IsModified - the checkbox is only enabled for
            // summary accounts), i.e. "treat this summary account as non-summary", so a
            // marked value must send summaryEnabled = false regardless of the DB flag.
            bool convertedToNonSummary = raw.EndsWith("~");
            var cleanValue = StripTrailingMarker(raw);
            if (string.IsNullOrEmpty(cleanValue))
                return null;

            if (cleanValue.StartsWith("--"))
            {
                return CreateNotInSegmentValue(cleanValue, segValues, segName, convertedToNonSummary);
            }

            return CreateInSegmentValue(cleanValue, segValues, segName, convertedToNonSummary);
        }

        private static string StripTrailingMarker(string normalizedValue)
        {
            if (string.IsNullOrEmpty(normalizedValue))
                return normalizedValue;

            return normalizedValue.EndsWith("~") ? normalizedValue.TrimEnd('~') : normalizedValue;
        }

        private static SegmentValue CreateLikeSegmentValue(string cleanValue)
        {
            return new SegmentValue
            {
                @operator = "LIKE",
                values = new[] { cleanValue },
                summaryEnabled = false
            };
        }

        private static SegmentValue CreateRangeSegmentValue(string normalizedItem)
        {
            // "--" (NOTBETWEEN) is always a prefix on the whole range expression, same
            // convention as the plain NOTIN case below - stripped positionally instead of
            // via a blanket Replace, which could otherwise corrupt a bound value that
            // happens to contain "--" itself. The Segment Values window
            // (SegmentSelectorViewModel.AddNotBetweenSelection) prefixes BOTH bounds
            // ("--1000|--2000"), so the right-hand bound's own "--" is stripped below too.
            bool isNotBetween = normalizedItem.StartsWith("--");
            var withoutPrefix = isNotBetween ? normalizedItem.Substring(2) : normalizedItem;

            var rangeValues = withoutPrefix.Split('|');
            if (rangeValues.Length != 2)
                return null;

            // Each bound gets its own trailing-marker strip - see StripTrailingMarker's
            // comment on CreateSingleSegmentValue for why a single strip on the
            // combined string (before this split) would miss the left-hand bound.
            var cleanedBounds = rangeValues
                .Select(v => StripTrailingMarker(NormalizeStrings(v)))
                .ToArray();

            // The left-hand bound's "--" went with the whole-expression prefix above; the
            // right-hand bound of "--X|--Y" still carries its own. Only stripped for
            // NOTBETWEEN, and only as a leading prefix, so a BETWEEN bound is never altered.
            if (isNotBetween && cleanedBounds[1].StartsWith("--"))
                cleanedBounds[1] = cleanedBounds[1].Substring(2).Trim();

            return new SegmentValue
            {
                @operator = isNotBetween ? "NOTBETWEEN" : "BETWEEN",
                values = cleanedBounds,
                summaryEnabled = false
            };
        }

        private static SegmentValue CreateNotInSegmentValue(string cleanValue, ObservableCollection<SegmentValueModel> segValues, string segName, bool convertedToNonSummary)
        {
            // "--" is confirmed prefix-only by convention - stripped positionally (2
            // chars) rather than via Replace("--", ""), which would also strip "--"
            // occurring anywhere else within the value.
            var withoutPrefix = cleanValue.Substring(2);
            return CreateComparisonSegmentValue("NOTIN", withoutPrefix, segValues, segName, convertedToNonSummary);
        }

        private static SegmentValue CreateInSegmentValue(string cleanValue, ObservableCollection<SegmentValueModel> segValues, string segName, bool convertedToNonSummary)
        {
            return CreateComparisonSegmentValue("IN", cleanValue, segValues, segName, convertedToNonSummary);
        }

        private static SegmentValue CreateComparisonSegmentValue(string operatorName, string cleanValue, ObservableCollection<SegmentValueModel> segValues, string segName, bool convertedToNonSummary)
        {
            var segmentValue = new SegmentValue
            {
                @operator = operatorName,
                values = new[] { cleanValue },
                // A trailing-"~"-marked value is a summary account the user converted to
                // non-summary - see CreateSingleSegmentValue.
                summaryEnabled = !convertedToNonSummary && GetSummaryEnabledStatus(cleanValue, segValues, segName)
            };
            return segmentValue;
        }

        private static bool GetSummaryEnabledStatus(string segmentValueText, ObservableCollection<SegmentValueModel> segValues, string segName)
        {
            var firstMatch = segValues.FirstOrDefault(s =>
                s.ApplicationColumnName == segName &&
                s.SegmentValue == segmentValueText
            );

            if (firstMatch == null)
                return false;

            return !string.Equals(firstMatch.SummaryFlag, "N", StringComparison.OrdinalIgnoreCase);
        }

        // ---- batch lookup cache (JSON refresh only) ----
        // CreateFromXllParameters reloads ledger reference data from SQLite on every call - fine for one cell
        // (single-cell refresh), ~10 ms x every request for a bulk refresh. Inside BeginBatchLookupCache() each
        // lookup runs once per key on the calling thread; outside it (UDF, single refresh) behaviour is unchanged.
        [ThreadStatic] private static Dictionary<string, object> _batchLookups;

        public static IDisposable BeginBatchLookupCache()
        {
            _batchLookups = new Dictionary<string, object>(StringComparer.Ordinal);
            return new BatchLookupScope();
        }

        private sealed class BatchLookupScope : IDisposable
        {
            public void Dispose() => _batchLookups = null;
        }

        private static T BatchMemo<T>(string key, Func<T> load)
        {
            if (_batchLookups == null) return load();
            if (_batchLookups.TryGetValue(key, out object cached)) return (T)cached;
            T value = load();
            _batchLookups[key] = value;
            return value;
        }

        private static ObservableCollection<SegmentValueModel> LoadSegmentValues(string ledgerName)
            => BatchMemo("segvals|" + ledgerName, () => LoadSegmentValuesCore(ledgerName));

        private static ObservableCollection<SegmentModel> LoadSegments(string ledgerName)
            => BatchMemo("segs|" + ledgerName, () => LoadSegmentsCore(ledgerName));

        private static ObservableCollection<SegmentValueModel> LoadSegmentValuesCore(string ledgerName)
        {
            ServiceLocator.Logger?.LogDebug($"BalanceDto.LoadSegmentValues: LedgerName={ledgerName}");
            try
            {
                var task = Task.Run(() =>
                {
                    var dataService = DataServiceLocator.SegmentDataService;
                    return dataService.GetSegmentValues(ledgerName);
                });

                if (task.Wait(TimeSpan.FromSeconds(180)))
                {
                    ServiceLocator.Logger?.LogDebug($"BalanceDto.LoadSegmentValues: returning {task.Result?.Count ?? 0} segment value(s) for LedgerName={ledgerName}");
                    return task.Result;
                }
                else
                {
                    throw new TimeoutException("Timeout loading segment values from service");
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "Failed to load segment values");
                return new ObservableCollection<SegmentValueModel>();
            }
        }

        private static ObservableCollection<SegmentModel> LoadSegmentsCore(string ledgerName)
        {
            ServiceLocator.Logger?.LogDebug($"BalanceDto.LoadSegments: LedgerName={ledgerName}");
            try
            {
                var task = Task.Run(() =>
                {
                    var dataService = DataServiceLocator.SegmentDataService;
                    return dataService.GetSegments(ledgerName);
                });

                if (task.Wait(TimeSpan.FromSeconds(180)))
                {
                    ServiceLocator.Logger?.LogDebug($"BalanceDto.LoadSegments: returning {task.Result?.Count ?? 0} segment(s) for LedgerName={ledgerName}");
                    return task.Result;
                }
                else
                {
                    throw new TimeoutException("Timeout loading segment values from service");
                }
            }
            catch (Exception ex)
            {
                ServiceLocator.Logger?.LogException(ex, "Failed to load segment values");
                return new ObservableCollection<SegmentModel>();
            }
        }
    }

    public class Balances
    {
        // excelSheet/inputFormula: set by the JSON refresh (/sheet-balances-json); inputFormula also for a balance with a
        // journal line attribute filter (OISR-23074). Otherwise null, so the /balance payload is unchanged (JsonGlobals skips nulls).
        public string excelSheet { get; set; }
        public string inputFormula { get; set; }
        public string excelCell { get; set; }
        public string cellSign { get; set; }
        public object[] ledgerIdList { get; set; }
        public string activity { get; set; }
        public string periodName { get; set; }
        public string balanceType { get; set; }
        public string currencyCode { get; set; }
        public bool isFunctionalCurrency { get; set; }
        public string translatedFlag { get; set; }
        public string actualFlag { get; set; }
        public string budgetName { get; set; }
        public string encumbranceName { get; set; }
        public object[] encumbranceTypeIdList { get; set; }
        public string jeSourceName { get; set; }
        public string jeCategoryName { get; set; }
        public string coaid { get; set; }
        public Segment[] segments { get; set; }
    }

    public class Segment
    {
        public long segmentValueSetId { get; set; }
        public int segmentNumber { get; set; }
        public SegmentValue[] segmentValues { get; set; }
    }

    public class SegmentValue
    {
        public string @operator { get; set; }
        public bool summaryEnabled { get; set; }
        public string[] values { get; set; }
    }
}
