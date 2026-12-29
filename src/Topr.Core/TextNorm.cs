using System;
using System.Text;
using System.Text.RegularExpressions;

namespace Topr.Core
{
    /// <summary>
    /// Text normalisation used to build stable identifiers from the visible labels of the form.
    /// Identity never depends on fonts, widths, colours or letter case.
    /// </summary>
    public static class TextNorm
    {
        private static readonly Regex White = new Regex(@"\s+", RegexOptions.Compiled);
        private static readonly Regex DigitsOnly = new Regex(@"^[0-9]{1,9}$", RegexOptions.Compiled);

        // A/B: each part is 0 or 1-3 digits without leading zeros, optional spaces around the slash.
        // Parts of 4+ digits (years), leading zeros (dates like 01/02) and any other separator do not match.
        private static readonly Regex PairPattern = new Regex(@"^([0-9]|[1-9][0-9]{0,2})\s*/\s*([0-9]|[1-9][0-9]{0,2})\z", RegexOptions.Compiled);

        /// <summary>Collapses whitespace and unifies typographic look-alikes, keeping letters.</summary>
        public static string Clean(string value)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;

            StringBuilder sb = new StringBuilder(value.Length);
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                switch (c)
                {
                    case '\u00A0': // no-break space
                    case '\t':
                    case '\r':
                    case '\n':
                        c = ' ';
                        break;
                    case '\u2010':
                    case '\u2011':
                    case '\u2012':
                    case '\u2013':
                    case '\u2014':
                    case '\u2212':
                        c = '-';
                        break;
                    case '\u00AB':
                    case '\u00BB':
                    case '\u201C':
                    case '\u201D':
                    case '\u201E':
                    case '\u2033':
                        c = '"';
                        break;
                    case '\u0451':
                        c = '\u0435'; // ё -> е
                        break;
                    case '\u0401':
                        c = '\u0415'; // Ё -> Е
                        break;
                }
                sb.Append(c);
            }

            return White.Replace(sb.ToString(), " ").Trim();
        }

        /// <summary>
        /// Identifier form of a label: cleaned and upper-cased. '|' is reserved as the path
        /// separator and is replaced inside labels, so a label can never forge a path.
        /// </summary>
        public static string Key(string value)
        {
            string cleaned = Clean(value).ToUpperInvariant();
            if (cleaned.IndexOf('|') < 0) return cleaned;
            return cleaned.Replace('|', '/');
        }

        /// <summary>
        /// Strict non-negative integer: digits only after cleaning, no signs, no separators,
        /// no decimals, at most 9 digits. Anything else is not a number for the pilot.
        /// </summary>
        public static bool TryParseCount(string value, out long result)
        {
            result = 0;
            string cleaned = Clean(value);
            if (!DigitsOnly.IsMatch(cleaned)) return false;
            return long.TryParse(cleaned, out result);
        }

        /// <summary>
        /// Value of a numeric report cell. Accepts a strict count (TryParseCount) or a pair «A/B», where B is the
        /// value that counts and A is only written next to it: «0/6» gives 6, «7/0» gives 0.
        /// Incomplete pairs, dates, decimals and anything else return false.
        /// </summary>
        public static bool TryParseReportValue(string value, out long result, out bool isPair)
        {
            result = 0;
            isPair = false;
            string cleaned = Clean(value);
            Match pair = PairPattern.Match(cleaned);
            if (pair.Success)
            {
                long b;
                if (!long.TryParse(pair.Groups[2].Value, System.Globalization.NumberStyles.None,
                                   System.Globalization.CultureInfo.InvariantCulture, out b)) return false;
                result = b;
                isPair = true;
                return true;
            }
            return TryParseCount(cleaned, out result);
        }

        public static bool IsDigits(string value)
        {
            return DigitsOnly.IsMatch(Clean(value));
        }

        /// <summary>Joins non-empty parts with a separator, never producing empty segments.</summary>
        public static string Join(string separator, System.Collections.Generic.IEnumerable<string> parts)
        {
            StringBuilder sb = new StringBuilder();
            foreach (string p in parts)
            {
                if (string.IsNullOrEmpty(p)) continue;
                if (sb.Length > 0) sb.Append(separator);
                sb.Append(p);
            }
            return sb.ToString();
        }

        /// <summary>Human readable path for the UI: keeps the nesting visible.</summary>
        public static string ToDisplayPath(System.Collections.Generic.IList<string> parts)
        {
            if (parts == null || parts.Count == 0) return string.Empty;
            return string.Join(" > ", parts);
        }
    }
}
