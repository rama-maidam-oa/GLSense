using GLSense.Common;
using System;
using Excel = Microsoft.Office.Interop.Excel;

namespace GLSense.Helpers
{
    public static class DrilldownHelpers
    {
        public static bool TryParse(string input, out DrilldownType result)
        {
            input = (input ?? string.Empty).Trim();
            return Enum.TryParse(input, ignoreCase: true, out result);
        }

        public static DrilldownType ParseOrDefault(string input, DrilldownType fallback = DrilldownType.BL)
        {
            return TryParse(input, out var dd) ? dd : fallback;
        }

        // Drilldown sheet-name marker: G1, or XEZ5 on sheets written by older builds (OISR-23106).
        public static string ReadSheetMarker(Excel.Worksheet sheet)
        {
            foreach (var address in new[] { AppConstants.DrilldownSheetMarkerCellAddress, AppConstants.LegacyDrilldownSheetMarkerCellAddress })
            {
                var cell = (Excel.Range)sheet.Range[address];
                var text = (cell?.Value2 ?? cell?.Value)?.ToString();
                if (!string.IsNullOrWhiteSpace(text))
                    return text;
            }
            return string.Empty;
        }

    }
}
