using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Topr.Core
{
    /// <summary>
    /// Who a theme comes from: the red label before each theme in the Word copy.
    /// Order: the person named in the file name; otherwise the person signed in the report header
    /// («Сведения о результатах работы … юстиции Фамилия И.О.»); otherwise the file name as an explicit source.
    /// Nothing is invented. When the file name and the header name different people, the label says so.
    /// </summary>
    public static class ThemeSource
    {
        // Surname and two initials: «Фамилия И.О.», «Фамилия_И_О» and similar.
        private static readonly Regex InitialsNamePattern = new Regex(
            @"(?<![\p{L}])([А-ЯЁ][а-яё]{2,})[\s_\-]+([А-ЯЁ])[\s_\.]*([А-ЯЁ])(?![\p{L}])", RegexOptions.CultureInvariant);

        // Full name: «Фамилия Имя Отчество».
        private static readonly Regex FullNamePattern = new Regex(
            @"(?<![\p{L}])([А-ЯЁ][а-яё]{2,})[\s_\-]+([А-ЯЁ][а-яё]{2,})[\s_\-]+([А-ЯЁ][а-яё]{2,})(?![\p{L}])", RegexOptions.CultureInvariant);

        // The signed line of the header: «… юстиции Фамилия И.О.».
        private static readonly Regex HeaderSignerPattern = new Regex(
            @"юстиции\s+([А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?)\s+([А-ЯЁ])\.\s*([А-ЯЁ])\.", RegexOptions.CultureInvariant);

        private const string HeaderLineMarker = "Сведения о результатах работы";

        /// <summary>The label for one theme. Never empty.</summary>
        public static string For(string fileName, string headerSigner)
        {
            string name = Path.GetFileNameWithoutExtension(fileName ?? string.Empty);
            string fromFile = PersonInFileName(name);
            string fromHeader = string.IsNullOrEmpty(headerSigner) ? null : headerSigner;

            if (fromFile != null && fromHeader != null && !SamePerson(fromFile, fromHeader))
            {
                return "[ФИО в имени файла и в шапке не совпадают: " + fromFile + " / " + fromHeader + "]";
            }
            if (fromFile != null) return fromFile;
            if (fromHeader != null) return fromHeader;
            return "[источник: " + name + "]";
        }

        /// <summary>
        /// The person signed in the header: the line containing «Сведения о результатах работы» and
        /// «юстиции Фамилия И.О.», read from the body paragraphs before the second table, that is from the text
        /// before the first table and from the paragraphs inside the first (service) table. Empty when there is no
        /// such line, or when the header names more than one person.
        /// </summary>
        public static string HeaderSigner(XDocument document)
        {
            if (document == null || document.Root == null) return string.Empty;
            XElement body = document.Root.Element(DocxIO.W + "body");
            if (body == null) return string.Empty;

            HashSet<string> found = new HashSet<string>(StringComparer.Ordinal);
            int tables = 0;
            foreach (XElement child in body.Elements())
            {
                if (child.Name == DocxIO.W + "tbl")
                {
                    tables++;
                    if (tables > 1) break;   // the second table and later are not the header
                    foreach (XElement p in child.Descendants(DocxIO.W + "p")) AddSigners(p, found);
                    continue;
                }
                if (child.Name == DocxIO.W + "p") AddSigners(child, found);
            }
            if (found.Count != 1) return string.Empty;
            foreach (string person in found) return person;
            return string.Empty;
        }

        private static void AddSigners(XElement paragraph, HashSet<string> found)
        {
            string text = ParagraphText(paragraph);
            if (text.IndexOf(HeaderLineMarker, StringComparison.OrdinalIgnoreCase) < 0) return;
            foreach (Match m in HeaderSignerPattern.Matches(text))
            {
                found.Add(m.Groups[1].Value + " " + m.Groups[2].Value + "." + m.Groups[3].Value + ".");
            }
        }

        private static string ParagraphText(XElement paragraph)
        {
            StringBuilder sb = new StringBuilder();
            foreach (XElement t in paragraph.Descendants(DocxIO.W + "t")) sb.Append(t.Value);
            return sb.ToString();
        }

        /// <summary>The one person named in the file name, or null when there is none or more than one candidate.</summary>
        private static string PersonInFileName(string name)
        {
            MatchCollection initials = InitialsNamePattern.Matches(name);
            MatchCollection full = FullNamePattern.Matches(name);
            if (initials.Count == 1 && full.Count == 0)
            {
                Match m = initials[0];
                return m.Groups[1].Value + " " + m.Groups[2].Value + "." + m.Groups[3].Value + ".";
            }
            if (initials.Count == 0 && full.Count == 1)
            {
                Match m = full[0];
                return m.Groups[1].Value + " " + m.Groups[2].Value + " " + m.Groups[3].Value;
            }
            return null;
        }

        // The same person: both initials are equal, and the surname is equal or differs only by the typical
        // genitive ending «-а» of a masculine surname on «-ов/-ев/-ёв/-ин/-ын/-ян» («Тестов» and «Тестова»,
        // «Тестян» and «Тестяна»).
        // Anything else is not the same person; the label then keeps both forms.
        private static bool SamePerson(string a, string b)
        {
            string[] pa = Parts(a);
            string[] pb = Parts(b);
            if (pa == null || pb == null) return false;
            return SurnamesAgree(pa[0], pb[0])
                && string.Equals(pa[1], pb[1], StringComparison.Ordinal)
                && string.Equals(pa[2], pb[2], StringComparison.Ordinal);
        }

        private static bool SurnamesAgree(string a, string b)
        {
            if (string.Equals(a, b, StringComparison.OrdinalIgnoreCase)) return true;
            string shorter = a.Length <= b.Length ? a : b;
            string longer = a.Length <= b.Length ? b : a;
            if (longer.Length != shorter.Length + 1) return false;
            if (!longer.EndsWith("а", StringComparison.OrdinalIgnoreCase)) return false;
            if (!string.Equals(longer.Substring(0, shorter.Length), shorter, StringComparison.OrdinalIgnoreCase)) return false;
            string stem = shorter.ToLowerInvariant();
            return stem.EndsWith("ов", StringComparison.Ordinal) || stem.EndsWith("ев", StringComparison.Ordinal)
                || stem.EndsWith("ёв", StringComparison.Ordinal) || stem.EndsWith("ин", StringComparison.Ordinal)
                || stem.EndsWith("ын", StringComparison.Ordinal) || stem.EndsWith("ян", StringComparison.Ordinal);
        }

        // [surname, first initial, second initial]; null when there are not two initials.
        private static string[] Parts(string fio)
        {
            string[] words = fio.Split(' ');
            if (words.Length < 2 || words[0].Length == 0) return null;
            StringBuilder letters = new StringBuilder();
            for (int i = 1; i < words.Length; i++)
            {
                foreach (char c in words[i])
                {
                    if (c >= 'А' && c <= 'Я' || c == 'Ё') letters.Append(c);
                }
            }
            if (letters.Length < 2) return null;
            return new string[] { words[0], letters[0].ToString(), letters[1].ToString() };
        }
    }
}
