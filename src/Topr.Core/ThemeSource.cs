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

        // Same surname and the same first initial: «Тестов Т.Т.» and «Тестов Тест Тестович» are the same person.
        private static bool SamePerson(string a, string b)
        {
            string[] pa = Parts(a);
            string[] pb = Parts(b);
            return string.Equals(pa[0], pb[0], StringComparison.OrdinalIgnoreCase)
                && string.Equals(pa[1], pb[1], StringComparison.OrdinalIgnoreCase);
        }

        private static string[] Parts(string fio)
        {
            string[] words = fio.Split(' ');
            string initial = words.Length > 1 && words[1].Length > 0 ? words[1].Substring(0, 1) : string.Empty;
            return new string[] { words[0], initial };
        }
    }
}
