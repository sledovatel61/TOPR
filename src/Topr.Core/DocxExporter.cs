using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace Topr.Core
{
    public sealed class ExportResult
    {
        public bool Ok;
        public string Error = string.Empty;
        public int Written;
        /// <summary>Rows written for section 3.2 (one per theme and source).</summary>
        public int ThemeRows;
        public string Path = string.Empty;
        public readonly IssueList Issues = new IssueList();
    }

    /// <summary>
    /// Writes results into a COPY of the approved template. Service rows, headers and block titles
    /// are never modified; numeric data cells receive values; section 3.2 gets one row per theme.
    /// </summary>
    public static class DocxExporter
    {
        public static ExportResult ExportSummary(string templatePath, PilotSummary summary, string outPath)
        {
            return ExportSummary(templatePath, summary, outPath, null);
        }

        public static ExportResult ExportSummary(string templatePath, PilotSummary summary, string outPath,
                                                 IList<string> protectedPaths)
        {
            ExportResult result = new ExportResult();
            result.Path = outPath;

            if (summary == null) { result.Error = "нет свода для экспорта"; return result; }
            if (IsProtected(outPath, templatePath, protectedPaths))
            {
                result.Error = "запись поверх исходного файла запрещена: " + outPath +
                               ". Итог всегда пишется в новый файл.";
                return result;
            }

            string error;
            XDocument document = DocxIO.LoadDocument(templatePath, out error);
            if (document == null) { result.Error = "шаблон не читается: " + error; return result; }

            TemplateModel model = TemplateExtractor.ExtractFromDocument(document, templatePath);
            if (!model.IsValid)
            {
                result.Error = "шаблон в момент экспорта не прошёл проверку: " + Issue.FormatAll(model.Issues);
                return result;
            }

            if (!string.Equals(model.Signature, summary.TemplateSignature, StringComparison.Ordinal))
            {
                result.Error = "свод построен по другому шаблону; экспорт остановлен, чтобы не записать числа не в те поля";
                return result;
            }

            for (int i = 0; i < summary.Fields.Count; i++)
            {
                FieldAggregate field = summary.Fields[i];
                if (!field.HasSum) continue;
                if (field.StructuralNa) continue;

                CellModel cell = FindCell(model, field.TableKey, field.RowKey, field.ColumnKey);
                if (cell == null)
                {
                    result.Issues.Add(Severity.Error, "export-cell-missing",
                        "позиция свода не найдена в шаблоне: " + field.FieldKey, field.RowDisplay);
                    continue;
                }

                SetCellText(cell.Node, field.Sum.ToString(CultureInfo.InvariantCulture));
                result.Written++;
            }

            string themesError = FillThemes(document, model, summary, result);
            if (themesError != null)
            {
                result.Error = themesError;
                return result;
            }

            // The test marker and the summary's diagnostics are not written into the Word copy: they go to the protocol (CSV).

            result.Issues.Add(Severity.Info, "export-untouched",
                "служебные строки, шапки и заголовки блоков не изменялись; раздел 3.2 записан строками тем: " +
                result.ThemeRows.ToString(CultureInfo.InvariantCulture), outPath);

            if (!DocxIO.SaveAsNewDocument(templatePath, document, outPath, out error))
            {
                result.Error = error;
                return result;
            }

            result.Ok = true;
            return result;
        }

        /// <summary>
        /// Writes what was actually read from one report back into a copy of the template.
        /// Used for the round-trip check and for showing a zone's numbers in the form layout.
        /// </summary>
        public static ExportResult ExportZone(string templatePath, ZoneReading zone, string outPath,
                                              string zoneLabel, string version)
        {
            return ExportZone(templatePath, zone, outPath, zoneLabel, version, null);
        }

        public static ExportResult ExportZone(string templatePath, ZoneReading zone, string outPath,
                                              string zoneLabel, string version, IList<string> protectedPaths)
        {
            ExportResult result = new ExportResult();
            result.Path = outPath;

            if (zone == null || !zone.Readable) { result.Error = "зона не прочитана"; return result; }
            if (IsProtected(outPath, templatePath, protectedPaths))
            {
                result.Error = "запись поверх исходного файла запрещена: " + outPath;
                return result;
            }

            string error;
            XDocument document = DocxIO.LoadDocument(templatePath, out error);
            if (document == null) { result.Error = "шаблон не читается: " + error; return result; }

            TemplateModel model = TemplateExtractor.ExtractFromDocument(document, templatePath);
            if (!model.IsValid)
            {
                result.Error = "шаблон не прошёл проверку: " + Issue.FormatAll(model.Issues);
                return result;
            }

            for (int i = 0; i < zone.Cells.Count; i++)
            {
                CellReading reading = zone.Cells[i];
                if (!reading.Countable) continue;

                CellModel cell = FindCell(model, reading.TableKey, reading.RowKey, reading.ColumnKey);
                if (cell == null || cell.StructuralNa) continue;

                SetCellText(cell.Node, reading.Number.ToString(CultureInfo.InvariantCulture));
                result.Written++;
            }

            AddMarker(document, "КОПИЯ ЗОНЫ (пилот): " + (zoneLabel ?? string.Empty) +
                                (string.IsNullOrEmpty(version) ? string.Empty : ", версия " + version) +
                                "; файл " + zone.FileName + "; sha256 " + Hashing.Short(zone.Sha256, 12) +
                                ". Пустые и изолированные позиции оставлены как в бланке. Это не официальный отчёт.");

            if (!DocxIO.SaveAsNewDocument(templatePath, document, outPath, out error))
            {
                result.Error = error;
                return result;
            }

            result.Ok = true;
            return result;
        }

        /// <summary>True when the target path is the template or any of the source reports.</summary>
        public static bool IsProtected(string outPath, string templatePath, IList<string> protectedPaths)
        {
            if (string.IsNullOrEmpty(outPath)) return true;

            string target;
            try { target = System.IO.Path.GetFullPath(outPath); }
            catch (Exception) { return true; }

            if (!string.IsNullOrEmpty(templatePath) && SamePath(target, templatePath)) return true;

            if (protectedPaths != null)
            {
                for (int i = 0; i < protectedPaths.Count; i++)
                {
                    if (SamePath(target, protectedPaths[i])) return true;
                }
            }
            return false;
        }

        private static bool SamePath(string fullTarget, string candidate)
        {
            if (string.IsNullOrEmpty(candidate)) return false;
            try
            {
                return string.Equals(fullTarget, System.IO.Path.GetFullPath(candidate), StringComparison.OrdinalIgnoreCase);
            }
            catch (Exception)
            {
                return false;
            }
        }

        public static CellModel FindCell(TemplateModel model, string tableKey, string rowKey, string columnKey)
        {
            TableModel table = model.FindTable(tableKey);
            if (table == null) return null;
            RowModel row = table.FindRow(rowKey);
            if (row == null) return null;
            for (int i = 0; i < row.Cells.Count; i++)
            {
                if (string.Equals(row.Cells[i].ColumnKey, columnKey, StringComparison.Ordinal)) return row.Cells[i];
            }
            return null;
        }

        /// <summary>
        /// Replaces the visible text of a cell while keeping its paragraph and run formatting.
        /// Extra paragraphs and runs are removed so that no stale numbers survive.
        /// </summary>
        public static void SetCellText(XElement tc, string text)
        {
            if (tc == null) return;
            XNamespace w = DocxIO.W;

            List<XElement> paragraphs = new List<XElement>();
            foreach (XElement p in tc.Elements(w + "p")) paragraphs.Add(p);

            XElement first;
            if (paragraphs.Count == 0)
            {
                first = new XElement(w + "p");
                tc.AddFirst(first);
            }
            else
            {
                first = paragraphs[0];
                for (int i = 1; i < paragraphs.Count; i++) paragraphs[i].Remove();
            }

            XElement rPr = null;
            foreach (XElement run in first.Elements(w + "r"))
            {
                XElement props = run.Element(w + "rPr");
                if (props != null) { rPr = props; break; }
            }

            List<XElement> toRemove = new List<XElement>();
            foreach (XElement child in first.Elements())
            {
                if (child.Name == w + "r" || child.Name == w + "t" || child.Name == w + "proofErr") toRemove.Add(child);
            }
            for (int i = 0; i < toRemove.Count; i++) toRemove[i].Remove();

            XElement newRun = new XElement(w + "r");
            if (rPr != null) newRun.Add(new XElement(rPr));
            AppendRunText(newRun, text ?? string.Empty, w);
            first.Add(newRun);
        }

        /// <summary>
        /// Section 3.2 in the copy: every theme of the summary becomes one row, cloned from the blank's own data row
        /// (same formatting, same cell layout). The header rows and the six tables stay as they are. Returns an error
        /// text, or null when the rows were written.
        /// </summary>
        private static string FillThemes(XDocument document, TemplateModel model, PilotSummary summary, ExportResult result)
        {
            TableModel canon = model.ThemesTable;
            if (canon == null) return "в шаблоне нет раздела 3.2: строки тем некуда записать";

            string error;
            List<GridTable> grids = GridTable.ReadBodyTables(document, out error);
            if (grids == null || error != null) return "раздел 3.2: " + (error ?? "таблицы не прочитаны");

            GridTable grid = null;
            for (int i = 0; i < grids.Count; i++)
            {
                if (grids[i].BodyIndex == canon.BodyIndex) { grid = grids[i]; break; }
            }
            if (grid == null) return "раздел 3.2 не найден в копии шаблона";

            int headerRows = canon.HeaderRowCount;
            if (headerRows <= 0 || grid.Rows.Count <= headerRows) return "в разделе 3.2 нет строки-шаблона для тем";

            GridRow templateRow = grid.Rows[grid.Rows.Count - 1];
            for (int c = 0; c < templateRow.Cells.Count; c++)
            {
                if (templateRow.Cells[c].Merge != VMergeKind.None)
                {
                    return "строка-шаблон раздела 3.2 содержит объединённые по вертикали ячейки; перенос тем остановлен";
                }
            }

            GridCell titleCell = templateRow.CellAt(0);
            if (titleCell == null) return "в строке-шаблоне раздела 3.2 нет клетки названия темы";

            int[] columnCell = new int[canon.Columns.Count];
            for (int k = 0; k < canon.Columns.Count; k++)
            {
                GridCell cell = templateRow.CellAt(canon.Columns[k].GridStart);
                if (cell == null) return "в строке-шаблоне раздела 3.2 нет клетки графы «" + canon.Columns[k].Display + "»";
                columnCell[k] = cell.CellIndex;
            }

            // An empty theme list still leaves one empty row, so the table keeps its shape.
            int rowCount = Math.Max(1, summary.Themes.Count);
            List<XElement> newRows = new List<XElement>();
            for (int i = 0; i < rowCount; i++)
            {
                ThemeEntry theme = i < summary.Themes.Count ? summary.Themes[i] : null;
                XElement tr = new XElement(templateRow.Node);
                List<XElement> cells = new List<XElement>(tr.Elements(DocxIO.W + "tc"));

                SetCellText(cells[titleCell.CellIndex], theme == null ? string.Empty : theme.TitleRaw);
                if (theme != null) AddSourcePrefix(cells[titleCell.CellIndex], ThemeSourceLabel(theme.File));
                for (int k = 0; k < canon.Columns.Count; k++)
                {
                    bool marked = theme != null && theme.CategoryKeys.Contains(canon.Columns[k].Key);
                    SetCellText(cells[columnCell[k]], marked ? FlagMark.Plus : string.Empty);
                }
                newRows.Add(tr);
            }

            for (int r = grid.Rows.Count - 1; r >= headerRows; r--) grid.Rows[r].Node.Remove();

            XElement anchor = grid.Rows[headerRows - 1].Node;
            for (int i = 0; i < newRows.Count; i++)
            {
                anchor.AddAfterSelf(newRows[i]);
                anchor = newRows[i];
            }

            result.ThemeRows = summary.Themes.Count;
            return null;
        }

        // ------------------------------------------------------------------ source of each theme (Word copy only)

        /// <summary>
        /// The label written in red before a theme in the Word copy. It is the person named in the file name when that
        /// is recognised without doubt («Фамилия И.О.» or «Фамилия Имя Отчество»); otherwise the file name itself,
        /// shown as an explicitly marked source «[источник: имя файла]». No name is ever invented.
        /// </summary>
        public static string ThemeSourceLabel(string fileName)
        {
            string name = Path.GetFileNameWithoutExtension(fileName ?? string.Empty);
            string person = RecognisePersonInFileName(name);
            return person ?? "[источник: " + name + "]";
        }

        // Surname and two initials: «Фамилия И.О.», «Фамилия_И_О» and similar.
        private static readonly Regex InitialsNamePattern = new Regex(
            @"(?<![\p{L}])([А-ЯЁ][а-яё]{2,})[\s_\-]+([А-ЯЁ])[\s_\.]*([А-ЯЁ])(?![\p{L}])", RegexOptions.CultureInvariant);

        // Full name: «Фамилия Имя Отчество».
        private static readonly Regex FullNamePattern = new Regex(
            @"(?<![\p{L}])([А-ЯЁ][а-яё]{2,})[\s_\-]+([А-ЯЁ][а-яё]{2,})[\s_\-]+([А-ЯЁ][а-яё]{2,})(?![\p{L}])", RegexOptions.CultureInvariant);

        /// <summary>The one person named in the file name, or null when there is none or more than one candidate.</summary>
        private static string RecognisePersonInFileName(string name)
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

        // Run-property children that come after w:color in the schema order: the colour is inserted before them.
        private static readonly string[] PropertiesAfterColor =
        {
            "spacing", "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect", "bdr", "shd",
            "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout", "specVanish", "oMath"
        };

        /// <summary>
        /// Two red runs in front of the theme title: «ФИО: » and the label. They are separate runs, so they can be
        /// edited or deleted without touching the title, which keeps its own formatting.
        /// </summary>
        private static void AddSourcePrefix(XElement tc, string label)
        {
            XNamespace w = DocxIO.W;
            XElement paragraph = tc.Element(w + "p");
            if (paragraph == null) return;

            XElement firstRun = paragraph.Element(w + "r");
            XElement sourceProps = firstRun == null ? null : firstRun.Element(w + "rPr");
            XElement fio = RedRun(w, sourceProps, "ФИО: ");
            XElement who = RedRun(w, sourceProps, label + " ");
            if (firstRun != null) firstRun.AddBeforeSelf(fio, who);
            else paragraph.Add(fio, who);
        }

        private static XElement RedRun(XNamespace w, XElement sourceProps, string text)
        {
            XElement props = sourceProps == null ? new XElement(w + "rPr") : new XElement(sourceProps);
            props.Elements(w + "color").Remove();

            XElement color = new XElement(w + "color", new XAttribute(w + "val", "FF0000"));
            XElement after = null;
            foreach (XElement child in props.Elements())
            {
                if (Array.IndexOf(PropertiesAfterColor, child.Name.LocalName) >= 0) { after = child; break; }
            }
            if (after != null) after.AddBeforeSelf(color);
            else props.Add(color);

            XElement run = new XElement(w + "r", props);
            run.Add(TextElement(w, text));
            return run;
        }

        /// <summary>Writes text into a run: line breaks and tabs become w:br and w:tab, so the report's layout survives.</summary>
        private static void AppendRunText(XElement run, string text, XNamespace w)
        {
            if (text.Length == 0)
            {
                run.Add(TextElement(w, string.Empty));
                return;
            }

            StringBuilder piece = new StringBuilder();
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '\n' || ch == '\t')
                {
                    if (piece.Length > 0)
                    {
                        run.Add(TextElement(w, piece.ToString()));
                        piece.Clear();
                    }
                    run.Add(new XElement(w + (ch == '\n' ? "br" : "tab")));
                }
                else
                {
                    piece.Append(ch);
                }
            }
            if (piece.Length > 0) run.Add(TextElement(w, piece.ToString()));
        }

        private static XElement TextElement(XNamespace w, string value)
        {
            XElement t = new XElement(w + "t", value);
            t.SetAttributeValue(DocxIO.Xml + "space", "preserve");
            return t;
        }

        /// <summary>Adds a visible marker paragraph at the end of the body (never replaces content).</summary>
        public static void AddMarker(XDocument document, string text)
        {
            if (document == null || document.Root == null || string.IsNullOrEmpty(text)) return;
            XNamespace w = DocxIO.W;

            XElement body = document.Root.Element(w + "body");
            if (body == null) return;

            XElement paragraph = new XElement(w + "p",
                new XElement(w + "pPr", new XElement(w + "jc", new XAttribute(w + "val", "center"))),
                new XElement(w + "r",
                    new XElement(w + "rPr", new XElement(w + "b")),
                    new XElement(w + "t", text)));

            XElement sectPr = body.Element(w + "sectPr");
            if (sectPr != null) sectPr.AddBeforeSelf(paragraph);
            else body.Add(paragraph);
        }
    }
}
