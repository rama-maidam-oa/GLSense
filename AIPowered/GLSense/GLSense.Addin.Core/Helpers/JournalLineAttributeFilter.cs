using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace GLSense.Addin.Core.Helpers
{
    /// <summary>
    /// OISR-23074: journal line attribute filter, the last GLSense_GetBalance argument (after the segments).
    /// Contract with the server: "ATTRIBUTE&lt;n&gt;=value" conditions (n = 1..20) joined by "|". A text that does
    /// not start with ATTRIBUTE is not a filter. In the formula a value can be a cell reference, written as an
    /// Excel concatenation: "ATTRIBUTE1="&amp;$B$2&amp;"|ATTRIBUTE3=TX".
    /// </summary>
    public static class JournalLineAttributeFilter
    {
        public const int MaxAttribute = 20;
        public const string FormatMessage =
            "Journal line attributes should be like ATTRIBUTE1=value|ATTRIBUTE2=value, with attributes between ATTRIBUTE1 and ATTRIBUTE20.";

        private static readonly Regex NameRegex = new(@"^\s*ATTRIBUTE(\d{1,2})\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled);

        /// <summary>1..20 for "ATTRIBUTE&lt;n&gt;" (any case), otherwise 0.</summary>
        public static int AttributeNumber(string name)
        {
            var m = NameRegex.Match(name ?? string.Empty);
            return m.Success && int.TryParse(m.Groups[1].Value, out int n) && n >= 1 && n <= MaxAttribute ? n : 0;
        }

        public static bool IsFilter(string text) =>
            Unquote(text).StartsWith("ATTRIBUTE", StringComparison.OrdinalIgnoreCase);

        private static string Unquote(string s) => (s ?? string.Empty).Trim().Trim('"', '“', '”').Trim();

        /// <summary>
        /// Parses "ATTRIBUTE1=v|ATTRIBUTE3=w" into (attribute number, value) in the order written.
        /// Returns null with <paramref name="error"/> set when the text cannot be read. Empty text: empty list.
        /// </summary>
        public static List<KeyValuePair<int, string>> Parse(string text, out string error)
        {
            error = null;
            var result = new List<KeyValuePair<int, string>>();
            if (string.IsNullOrWhiteSpace(text))
                return result;

            var seen = new HashSet<int>();
            foreach (var condition in text.Split('|'))
            {
                int eq = condition.IndexOf('=');
                int n = eq > 0 ? AttributeNumber(condition.Substring(0, eq)) : 0;
                if (n == 0)
                {
                    error = FormatMessage;
                    return null;
                }
                if (!seen.Add(n))
                {
                    error = $"Journal line attribute ATTRIBUTE{n} is given more than once.";
                    return null;
                }
                result.Add(new KeyValuePair<int, string>(n, condition.Substring(eq + 1).Trim()));
            }
            return result;
        }

        /// <summary>Joins conditions back to filter text, ordered by attribute number; conditions without a value are left out.</summary>
        public static string Join(IEnumerable<KeyValuePair<int, string>> conditions) =>
            string.Join("|", conditions
                .Where(c => !string.IsNullOrWhiteSpace(c.Value))
                .OrderBy(c => c.Key)
                .Select(c => $"ATTRIBUTE{c.Key}={c.Value.Trim()}"));

        /// <summary>A value counts as a cell reference only with no "=" or "|", a "$", and a valid range.</summary>
        public static bool IsCellReference(string s) =>
            !string.IsNullOrWhiteSpace(s) && s.IndexOf('=') < 0 && s.IndexOf('|') < 0 &&
            s.IndexOf('$') >= 0 && ExcelRangeHelper.IsRealRange(s.Trim());

        public static string Quote(string s) => "\"" + (s ?? string.Empty).Replace("\"", "\"\"") + "\"";

        /// <summary>
        /// The formula argument for the filter text box or the whole-filter reference: "" when empty, the bare
        /// reference, a quoted text, or a concatenation of quoted pieces and value references.
        /// Callers validate the text with <see cref="Parse"/> first.
        /// </summary>
        public static string ToFormulaArgument(string text, string wholeFilterReference)
        {
            if (!string.IsNullOrWhiteSpace(wholeFilterReference))
                return wholeFilterReference.Trim();

            var conditions = Parse(text, out _);
            if (conditions == null || conditions.Count == 0)
                return "\"\"";

            var pieces = new List<string>();
            var literal = new StringBuilder();
            for (int i = 0; i < conditions.Count; i++)
            {
                literal.Append(i > 0 ? "|" : "").Append("ATTRIBUTE").Append(conditions[i].Key).Append('=');
                string value = conditions[i].Value;
                if (IsCellReference(value))
                {
                    pieces.Add(Quote(literal.ToString()));
                    literal.Clear();
                    pieces.Add(value.Trim());
                }
                else
                {
                    literal.Append(value);
                }
            }
            if (literal.Length > 0)
                pieces.Add(Quote(literal.ToString()));

            return string.Join("&", pieces);
        }

        /// <summary>
        /// Reverse of <see cref="ToFormulaArgument"/>, from the argument as written in the cell (with its quotes):
        /// a bare reference goes to <paramref name="wholeFilterReference"/>, anything else to <paramref name="text"/>
        /// with the quotes and "&amp;" removed ("ATTRIBUTE1="&amp;$B$2 -> ATTRIBUTE1=$B$2).
        /// </summary>
        public static void FromFormulaArgument(string argument, out string text, out string wholeFilterReference)
        {
            text = string.Empty;
            wholeFilterReference = string.Empty;
            var arg = (argument ?? string.Empty).Trim();
            if (arg.Length == 0 || arg == "\"\"")
                return;

            var sb = new StringBuilder();
            bool anyQuoted = false;
            foreach (var token in SplitConcatenation(arg))
            {
                var t = token.Trim();
                if (t.Length >= 2 && t[0] == '"' && t[t.Length - 1] == '"')
                {
                    anyQuoted = true;
                    sb.Append(t.Substring(1, t.Length - 2).Replace("\"\"", "\""));
                }
                else
                {
                    sb.Append(t);
                }
            }

            if (!anyQuoted && ExcelRangeHelper.IsRealRange(arg))
                wholeFilterReference = arg;
            else
                text = sb.ToString();
        }

        // Splits on "&" outside double quotes.
        private static IEnumerable<string> SplitConcatenation(string s)
        {
            var current = new StringBuilder();
            bool inQuotes = false;
            foreach (char ch in s)
            {
                if (ch == '"') inQuotes = !inQuotes;
                if (ch == '&' && !inQuotes)
                {
                    yield return current.ToString();
                    current.Clear();
                }
                else
                {
                    current.Append(ch);
                }
            }
            yield return current.ToString();
        }

        /// <summary>The evaluated filter among GLSense_GetBalance arguments (segment slots, index 12 on), or "".</summary>
        public static string FindInArguments(IList<string> args)
        {
            if (args == null) return string.Empty;
            for (int i = args.Count - 1; i >= 12; i--)
                if (IsFilter(args[i]))
                    return Unquote(args[i]);
            return string.Empty;
        }

        /// <summary>
        /// Formula text the server reads the filter from (inputFormula): every argument quoted, the filter as the
        /// last one, already resolved.
        /// </summary>
        public static string BuildInputFormula(IList<string> args, string filter)
        {
            var parts = args.Take(11).Select(Unquote).ToList();
            var segments = args.Skip(11).Where(a => !IsFilter(a)).Select(Unquote).ToList();
            while (segments.Count > 0 && segments[segments.Count - 1].Length == 0)
                segments.RemoveAt(segments.Count - 1);
            parts.AddRange(segments);
            parts.Add(filter ?? string.Empty);
            return "GLSENSE_GETBALANCE(" + string.Join(",", parts.Select(Quote)) + ")";
        }
    }
}
