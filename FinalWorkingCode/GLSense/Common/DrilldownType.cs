using System.ComponentModel;

namespace GLSense.Common
{
    /// <summary>
    /// Supported drilldown types. Annotated with descriptions for display text.
    /// </summary>
    public enum DrilldownType
    {
        [Description("Balances Drilldown")]
        BL,

        [Description("Journals Drilldown")]
        JL,

        [Description("SubLedgers Drilldown")]
        SL,

        [Description("Balances to Journals Drilldown")]
        BL_JL,

        [Description("Balances to Sub-Ledgers Drilldown")]
        BL_SL,

        [Description("Balances Drilldown to Sub-Ledgers Drilldown")]
        BLDD_SL,

        [Description("Balances Drilldown to Unified Drilldown")]
        BLDD_UF,

        [Description("Unified Drilldown")]
        UF,

        [Description("Custom Drilldown")]
        CM,

        // OISR-22823: Full Journal Entry drilldown from a journal sheet (DD_FJE.cs). The result
        // is journal data, so it is written like a journal sheet (subledger and attachment
        // links) and Subledger drilldown is enabled on it.
        [Description("Full Journal Entry")]
        JE
    }
}
