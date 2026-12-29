using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml.Linq;

namespace Topr.Core
{
    public enum ValueState
    {
        /// <summary>Strict non-negative integer greater than zero, or B of a «A/B» cell.</summary>
        Number = 0,
        /// <summary>An explicit "0" written in the cell. Different from empty.</summary>
        Zero = 1,
        /// <summary>Cell exists but holds nothing. A recognised numeric position with an empty cell counts as 0 by default
        /// and is listed in the protocol.</summary>
        Empty = 2,
        /// <summary>The form itself merges this position across rows/columns: not separable.</summary>
        StructuralNa = 3,
        /// <summary>Not a strict non-negative integer: letters, signs, decimals, separators.</summary>
        InvalidText = 4,
        /// <summary>Canonical position absent in this report.</summary>
        MissingCell = 5,
        /// <summary>Merges in this report differ from the approved template.</summary>
        MergeMismatch = 6,
        /// <summary>Column not present in this report.</summary>
        MissingColumn = 7,
        /// <summary>Row not present in this report.</summary>
        MissingRow = 8,
        /// <summary>Report cell that has no canonical position.</summary>
        Unmapped = 9,
        /// <summary>
        /// A numeric cell with text and no digit at all («/», «.», «-», a dash). It is not zero and not a fraction:
        /// it is skipped, keeps its raw text in the protocol, and does not block. The summary is marked incomplete.
        /// </summary>
        SkippedText = 10,
        /// <summary>Unknown value the operator confirmed for this exact field: neither zero nor a fraction.
        /// The total stays empty and the summary is incomplete.</summary>
        Excluded = 11
    }

    public sealed class CellReading
    {
        public string TableKey = string.Empty;
        public string RowKey = string.Empty;
        public string RowDisplay = string.Empty;
        public string ColumnKey = string.Empty;
        public string ColumnDisplay = string.Empty;
        public string FieldKey = string.Empty;
        public string Raw = string.Empty;
        public ValueState State = ValueState.Empty;
        public long Number;
        public string Note = string.Empty;
        public int GridStart;
        public int GridSpan = 1;

        /// <summary>Physical place of the report cell (table, row, cell as Word counts them); null when there is none.</summary>
        public SourceRef Source;

        public bool Countable
        {
            get { return State == ValueState.Number || State == ValueState.Zero; }
        }

        public string StateText
        {
            get { return StateToText(State); }
        }

        public static string StateToText(ValueState state)
        {
            switch (state)
            {
                case ValueState.Number: return "число";
                case ValueState.Zero: return "явный 0";
                case ValueState.Empty: return "пусто";
                case ValueState.StructuralNa: return "структурно неприменимо";
                case ValueState.InvalidText: return "не число";
                case ValueState.MissingCell: return "нет ячейки";
                case ValueState.MergeMismatch: return "другое объединение";
                case ValueState.MissingColumn: return "нет колонки";
                case ValueState.MissingRow: return "нет строки";
                case ValueState.SkippedText: return "нецифровая отметка (пропущено)";
                case ValueState.Excluded: return "исключено оператором (не ноль)";
                default: return "вне шаблона";
            }
        }
    }

    public sealed class ThemeRowReading
    {
        /// <summary>Title as the report shows it (line breaks and tabs kept), for the Word copy.</summary>
        public string TitleRaw = string.Empty;
        /// <summary>Title normalised for display and matching.</summary>
        public string Title = string.Empty;
        /// <summary>1-based physical row of the report table.</summary>
        public int Row;
        /// <summary>Every report column with its normalised value (keys and values in report order).</summary>
        public readonly List<string> FlagKeys = new List<string>();
        public readonly List<string> FlagValues = new List<string>();
        /// <summary>Categories marked with «+»: blank heading keys and display names, in report column order.</summary>
        public readonly List<string> CategoryKeys = new List<string>();
        public readonly List<string> Categories = new List<string>();
    }

    /// <summary>Everything read from one report file, with per-position states and quarantine lists.</summary>
    public sealed class ZoneReading
    {
        public string FilePath = string.Empty;
        public string FileName = string.Empty;
        /// <summary>The person signed in the report header, or empty (see ThemeSource.HeaderSigner).</summary>
        public string HeaderSigner = string.Empty;
        public string Sha256 = string.Empty;
        public FormatProbeResult Format;
        public bool Readable;
        public int TablesMatched;
        public int TablesExpected;
        public string StructureHash = string.Empty;

        public readonly List<CellReading> Cells = new List<CellReading>();
        public readonly IssueList Issues = new IssueList();
        public readonly Dictionary<string, string> UnmatchedRows = new Dictionary<string, string>();

        /// <summary>One line per unmatched row: its physical row, the header/data choice and its physical cells.</summary>
        public readonly List<string> UnmatchedDetails = new List<string>();
        /// <summary>The same unmatched rows, each with its physical place in the file (Text = the detail line).</summary>
        public readonly List<SourceRef> UnmatchedSources = new List<SourceRef>();
        public readonly List<string> ExtraColumns = new List<string>();
        public readonly List<string> MissingColumns = new List<string>();
        /// <summary>Missing and extra columns with the table they belong to (Text = what is missing).</summary>
        public readonly List<SourceRef> MissingColumnRefs = new List<SourceRef>();
        public readonly List<SourceRef> ExtraColumnRefs = new List<SourceRef>();
        public readonly List<ThemeRowReading> Themes = new List<ThemeRowReading>();
        public readonly List<string> Notes = new List<string>();

        /// <summary>Numbers that belong to no graph of the blank. Never assigned to a column; blocks unless confirmed.</summary>
        public readonly List<IsolatedCell> Orphans = new List<IsolatedCell>();
        public readonly List<IgnoredTrailer> IgnoredTrailers = new List<IgnoredTrailer>();

        public int CountOf(ValueState state)
        {
            int n = 0;
            for (int i = 0; i < Cells.Count; i++) if (Cells[i].State == state) n++;
            return n;
        }

        /// <summary>True when every canonical position is present and every row/column matched.</summary>
        public bool StructureComplete
        {
            get
            {
                if (!Readable) return false;
                if (TablesMatched != TablesExpected) return false;
                if (UnmatchedRows.Count > 0) return false;
                if (MissingColumns.Count > 0) return false;
                if (ExtraColumns.Count > 0) return false;
                for (int i = 0; i < Cells.Count; i++)
                {
                    ValueState s = Cells[i].State;
                    if (s == ValueState.MissingCell || s == ValueState.MergeMismatch ||
                        s == ValueState.MissingColumn || s == ValueState.MissingRow || s == ValueState.Unmapped)
                    {
                        return false;
                    }
                }
                return true;
            }
        }

        public int IsolatedCount
        {
            get
            {
                int n = 0;
                for (int i = 0; i < Cells.Count; i++)
                {
                    ValueState s = Cells[i].State;
                    if (s == ValueState.InvalidText || s == ValueState.MissingCell || s == ValueState.MergeMismatch ||
                        s == ValueState.MissingColumn || s == ValueState.MissingRow || s == ValueState.Unmapped) n++;
                }
                return n;
            }
        }

        public CellReading FindReading(string fieldKey)
        {
            for (int i = 0; i < Cells.Count; i++)
            {
                if (string.Equals(Cells[i].FieldKey, fieldKey, StringComparison.Ordinal)) return Cells[i];
            }
            return null;
        }
    }

    /// <summary>
    /// Reads one report against the canonical template. Nothing is ever invented: an unknown
    /// structure, an ambiguous permutation or a gap becomes an explicit isolated state.
    /// </summary>
    /// <summary>A number in a data row that covers no graph of the blank. Shown exactly as it stands.</summary>
    /// <summary>
    /// A number beyond the signed grid of a full-width section band: a markup defect outside the table. It is listed
    /// with its raw text and never assigned to a graph, never counted and never blocking.
    /// </summary>
    public sealed class IgnoredTrailer
    {
        public string FileName = string.Empty;
        public string TableKey = string.Empty;
        public string RowDisplay = string.Empty;
        public int Column;
        public string Raw = string.Empty;
    }

    public sealed class IsolatedCell
    {
        public string FileName = string.Empty;
        public string TableKey = string.Empty;
        public string RowKey = string.Empty;
        public string RowDisplay = string.Empty;
        public int Column;
        public string Raw = string.Empty;
        public SourceRef Source;

        /// <summary>Stable identity of this field: file, table, row and grid position.</summary>
        public string Signature = string.Empty;
    }

    public static class ReportReader
    {
        public static ZoneReading Read(string path, TemplateModel template, IDictionary<string, string> rowBindings)
        {
            if (!IsLegacyDocFile(path)) return ReadPrepared(path, path, template, rowBindings);

            // Legacy .doc: Word saves a temporary .docx copy; the source file is never opened by Word.
            string docx;
            string convertError;
            if (!LegacyDocConverter.TryConvert(path, out docx, out convertError))
            {
                ZoneReading failed = new ZoneReading();
                failed.FilePath = path ?? string.Empty;
                try { failed.FileName = Path.GetFileName(path); }
                catch (Exception) { failed.FileName = path; }
                failed.Sha256 = Hashing.Sha256File(path);
                failed.Format = FormatProbe.Probe(path);
                failed.Issues.Add(Severity.Error, "doc-convert", convertError, failed.FileName);
                return failed;
            }

            try
            {
                ZoneReading converted = ReadPrepared(path, docx, template, rowBindings);
                converted.Notes.Add("файл .doc прочитан через Word: во временной копии сохранён .docx, исходный файл не изменён");
                return converted;
            }
            finally
            {
                LegacyDocConverter.Cleanup(docx);
            }
        }

        private static bool IsLegacyDocFile(string path)
        {
            if (string.IsNullOrEmpty(path)) return false;
            try
            {
                if (!File.Exists(path)) return false;
                return FormatProbe.Probe(path).Kind == FormatKind.LegacyDoc;
            }
            catch (Exception)
            {
                return false;
            }
        }

        /// <summary>
        /// Reads a report. <paramref name="path"/> is the file the user sees (hash, name, format);
        /// <paramref name="readPath"/> is the file whose content is parsed: the same file, or a temporary .docx copy
        /// of a legacy .doc.
        /// </summary>
        private static ZoneReading ReadPrepared(string path, string readPath, TemplateModel template, IDictionary<string, string> rowBindings)
        {
            ZoneReading zone = new ZoneReading();
            zone.FilePath = path ?? string.Empty;
            try { zone.FileName = Path.GetFileName(path); }
            catch (Exception) { zone.FileName = path; }
            zone.Sha256 = Hashing.Sha256File(path);

            if (template == null || !template.IsValid)
            {
                zone.Issues.Add(Severity.Error, "template-invalid", "шаблон не загружен или не прошёл проверку", zone.FileName);
                return zone;
            }

            zone.Format = FormatProbe.Probe(path);
            bool converted = !string.Equals(readPath, path, StringComparison.Ordinal);
            if (!converted && !zone.Format.IsWordprocessing)
            {
                zone.Issues.Add(Severity.Error, "format", zone.Format.KindText + ". " + zone.Format.Advice, zone.FileName);
                return zone;
            }

            string error;
            XDocument document = DocxIO.LoadDocument(readPath, out error);
            if (document == null)
            {
                zone.Issues.Add(Severity.Error, "unreadable", "документ не читается: " + error, zone.FileName);
                return zone;
            }

            zone.HeaderSigner = ThemeSource.HeaderSigner(document);

            List<GridTable> grids = GridTable.ReadBodyTables(document, out error);
            if (grids == null || grids.Count == 0)
            {
                zone.Issues.Add(Severity.Error, "no-tables", "в документе нет таблиц в body: " + error, zone.FileName);
                return zone;
            }

            zone.Readable = true;

            // vMerge labels must be visible before any key is derived (same rule as the template).
            for (int g = 0; g < grids.Count; g++) grids[g].PropagateVerticalMerges();

            List<TableModel> numeric = template.NumericTables;
            zone.TablesExpected = numeric.Count;

            bool[] used = new bool[grids.Count];
            StringBuilder structHash = new StringBuilder();

            // Table #1 of the form is the title/attachment header: mark it so it is not
            // reported as a foreign table. It is never read and never edited.
            if (template.ServiceTable != null && GridShape.DetectHeaderRows(grids[0]) == 0)
            {
                used[0] = true;
            }

            for (int i = 0; i < numeric.Count; i++)
            {
                TableModel canon = numeric[i];
                int best = -1;
                int bestScore = int.MinValue;
                for (int g = 0; g < grids.Count; g++)
                {
                    if (used[g]) continue;
                    int score;
                    if (Score(grids[g], canon, out score) && score > bestScore)
                    {
                        bestScore = score;
                        best = g;
                    }
                }

                if (best < 0)
                {
                    zone.Issues.Add(Severity.Error, "table-missing",
                        canon.TableKey + ": не найдена таблица, соответствующая утверждённому шаблону", zone.FileName);
                    AddMissingTable(zone, canon, "таблица не найдена в отчёте");
                    structHash.Append(canon.TableKey).Append(":MISSING;");
                    continue;
                }

                used[best] = true;
                zone.TablesMatched++;
                ReadTable(grids[best], canon, template, zone, rowBindings, structHash);
            }

            ReadThemes(grids, used, template, zone);

            for (int g = 0; g < grids.Count; g++)
            {
                if (used[g]) continue;
                zone.Issues.Add(Severity.Warning, "foreign-table",
                    "в документе есть таблица вне утверждённого шаблона (позиция " + (g + 1) + " из " + grids.Count +
                    "). Её содержимое не читается и не суммируется.", zone.FileName, SourceRef.OfTable(grids[g].BodyIndex));
            }

            zone.StructureHash = Hashing.Sha256Text(structHash.ToString());
            return zone;
        }

        /// <summary>
        /// Section 3.2 («Название темы» + знак «+» по категориям). Every row with a title, or with a mark, becomes one
        /// theme of this source. Columns are matched by their headings, never by position. Whatever cannot be attributed
        /// with certainty (an unknown mark, a mark under an unnamed or unknown column, a mark without a title) is an Error
        /// with the row coordinate: nothing is shifted and nothing is guessed.
        /// </summary>
        private static void ReadThemes(List<GridTable> grids, bool[] used, TemplateModel template, ZoneReading zone)
        {
            TableModel canon = template.ThemesTable;
            if (canon == null) return;

            List<int> candidates = new List<int>();
            for (int g = 0; g < grids.Count; g++)
            {
                if (used[g]) continue;
                if (!IsThemesTableHeader(grids[g])) continue;
                candidates.Add(g);
                used[g] = true;
            }

            if (candidates.Count == 0)
            {
                zone.Issues.Add(Severity.Warning, "themes-missing",
                    "таблица 3.2 (темы, знак «+») не найдена в отчёте: переносить нечего; проверьте бланк и отчёт", zone.FileName);
                return;
            }

            if (candidates.Count > 1)
            {
                zone.Issues.Add(Severity.Error, "themes-ambiguous",
                    "в отчёте несколько таблиц тем («Название темы»): не понятно, какую переносить; раздел 3.2 не переносится",
                    zone.FileName, SourceRef.OfTable(grids[candidates[1]].BodyIndex));
                return;
            }

            GridTable grid = grids[candidates[0]];
            grid.PropagateVerticalMerges();
            int hr = GridShape.DetectThemesHeaderRows(grid);
            if (hr == 0)
            {
                zone.Issues.Add(Severity.Error, "themes-no-header",
                    "таблица тем (таблица " + (grid.BodyIndex + 1) + " в документе): не найдена строка заголовков граф",
                    zone.FileName, SourceRef.OfTable(grid.BodyIndex));
                return;
            }

            int ds = GridShape.DetectDataStart(grid, hr);
            List<ColumnModel> cols = GridShape.Columns(grid, hr, ds);

            HashSet<string> namedKeys = new HashSet<string>();
            for (int c = 0; c < cols.Count; c++)
            {
                if (cols[c].Key.Length == 0) continue;
                if (!namedKeys.Add(cols[c].Key))
                {
                    zone.Issues.Add(Severity.Error, "themes-duplicate-column",
                        "таблица тем: графа «" + cols[c].Display + "» названа дважды; не понятно, какая из них какая",
                        zone.FileName, SourceRef.OfTable(grid.BodyIndex));
                    return;
                }
            }

            List<string> missing = new List<string>();
            for (int i = 0; i < canon.Columns.Count; i++)
            {
                if (!namedKeys.Contains(canon.Columns[i].Key)) missing.Add(canon.Columns[i].Display);
            }
            if (missing.Count > 0)
            {
                zone.Issues.Add(Severity.Warning, "themes-column-missing",
                    "таблица тем: в отчёте нет графы «" + string.Join("», «", missing.ToArray()) +
                    "»; отметки под ней не переносятся, строки с «+» там не угадываются",
                    zone.FileName, SourceRef.OfTable(grid.BodyIndex));
            }

            int themeCount = 0;
            int markCount = 0;
            for (int r = hr; r < grid.Rows.Count; r++)
            {
                GridRow gridRow = grid.Rows[r];
                GridCell titleCell = gridRow.CellAt(0);
                string titleRaw = titleCell == null ? string.Empty : titleCell.Text;
                string title = TextNorm.Clean(titleRaw);
                string where = "строка " + (gridRow.Index + 1) + " таблицы тем";

                // The training row of the blank is not a theme: it is skipped together with its marks, and this is reported.
                if (title == "Например (расследование преступлений в сфере жилищно-коммунального хозяйства)")
                {
                    zone.Issues.Add(Severity.Info, "themes-example-skipped",
                        where + ": учебная строка «" + title + "» не переносится вместе с отметками",
                        zone.FileName, SourceRef.OfRow(gridRow));
                    continue;
                }

                ThemeRowReading theme = new ThemeRowReading();
                theme.TitleRaw = titleRaw;
                theme.Title = title;
                theme.Row = gridRow.Index + 1;
                bool anyMark = false;
                bool rowBad = false;

                // Every category column shows its own value (for display only).
                for (int c = 0; c < cols.Count; c++)
                {
                    GridCell shown = gridRow.CellAt(cols[c].GridStart);
                    theme.FlagKeys.Add(cols[c].Key);
                    theme.FlagValues.Add(shown == null ? string.Empty : TextNorm.Clean(shown.Text));
                }

                // Marks are attributed per PHYSICAL cell, never per grid position: one «+» that spans two graphs,
                // or a mark inside a vertically merged cell (copied into the rows below), is not guessed.
                for (int k = 0; k < gridRow.Cells.Count; k++)
                {
                    GridCell cell = gridRow.Cells[k];
                    if (cell == titleCell) continue;

                    string value = TextNorm.Clean(cell.Text);
                    if (value.Length == 0) continue;
                    anyMark = true;

                    if (cell.Merge != VMergeKind.None)
                    {
                        zone.Issues.Add(Severity.Error, "themes-merged-mark",
                            where + ": знак «" + value + "» в ячейке, объединённой по вертикали; не понятно, к какой теме он относится",
                            zone.FileName, SourceRef.OfCell(cell));
                        rowBad = true;
                        continue;
                    }

                    List<ColumnModel> under = new List<ColumnModel>();
                    for (int c = 0; c < cols.Count; c++)
                    {
                        if (cell.ColumnStart <= cols[c].GridEnd && cell.ColumnEnd >= cols[c].GridStart) under.Add(cols[c]);
                    }
                    if (under.Count != 1 || cell.ColumnStart < under[0].GridStart || cell.ColumnEnd > under[0].GridEnd)
                    {
                        zone.Issues.Add(Severity.Error, "themes-merged-mark",
                            where + ": знак «" + value + "» занимает несколько граф или выходит за пределы графы; не понятно, к какой категории он относится",
                            zone.FileName, SourceRef.OfCell(cell));
                        rowBad = true;
                        continue;
                    }

                    ColumnModel column = under[0];
                    string heading = column.Display.Length > 0 ? column.Display : "(без заголовка)";
                    ColumnModel blankColumn = column.Key.Length == 0 ? null : canon.FindColumn(column.Key);
                    if (blankColumn == null)
                    {
                        zone.Issues.Add(Severity.Error, "themes-unknown-column",
                            where + ": значение «" + value + "» под графой «" + heading +
                            "», которой нет в бланке; не понятно, в какую категорию его переносить",
                            zone.FileName, SourceRef.OfCell(cell));
                        rowBad = true;
                        continue;
                    }

                    if (!FlagMark.IsPlus(value))
                    {
                        zone.Issues.Add(Severity.Error, "themes-unknown-mark",
                            where + ", тема «" + title + "»: в графе «" + heading + "» знак «" + value +
                            "»; переносится только «+». Тема не переносится, пока отметка не понятна",
                            zone.FileName, SourceRef.OfCell(cell));
                        rowBad = true;
                        continue;
                    }

                    if (theme.CategoryKeys.Contains(blankColumn.Key))
                    {
                        zone.Issues.Add(Severity.Error, "themes-duplicate-mark",
                            where + ": две отметки «+» в графе «" + heading + "»; не понятно, какая из них верная",
                            zone.FileName, SourceRef.OfCell(cell));
                        rowBad = true;
                        continue;
                    }

                    theme.CategoryKeys.Add(blankColumn.Key);
                    theme.Categories.Add(blankColumn.Display);
                }

                if (!anyMark && title.Length == 0) continue;

                if (title.Length == 0)
                {
                    zone.Issues.Add(Severity.Error, "themes-no-title",
                        where + ": есть отметка, но нет названия темы; не понятно, к какой теме её относить",
                        zone.FileName, SourceRef.OfRow(gridRow));
                    continue;
                }

                if (titleCell != null && titleCell.Merge == VMergeKind.Continue)
                {
                    zone.Issues.Add(Severity.Error, "themes-merged-title",
                        where + ": название темы объединено по вертикали; сколько тем в этой группе, не понятно",
                        zone.FileName, SourceRef.OfRow(gridRow));
                    continue;
                }

                if (rowBad) continue;

                zone.Themes.Add(theme);
                themeCount++;
                markCount += theme.CategoryKeys.Count;
            }

            zone.Notes.Add("Раздел 3.2 (темы, знак «+»): тем " + themeCount.ToString(CultureInfo.InvariantCulture) +
                           ", отметок «+» " + markCount.ToString(CultureInfo.InvariantCulture) +
                           ". Переносятся в свод по категориям.");
            zone.Issues.Add(Severity.Info, "themes-moved",
                "раздел 3.2: темы перенесены в свод построчно, по категориям из отметок «+»", zone.FileName);
        }

        private static bool Score(GridTable grid, TableModel canon, out int score)
        {
            score = int.MinValue;
            if (canon.Columns.Count == 0) return false;

            List<ColumnModel> cols;
            int hrIgnored;
            int dsIgnored;
            bool exact;
            bool byTemplateIgnored;
            ResolveColumns(grid, canon, out cols, out hrIgnored, out dsIgnored, out exact, out byTemplateIgnored);

            int hit = 0;
            for (int c = 0; c < cols.Count; c++)
            {
                if (cols[c].Key.Length > 0 && canon.FindColumn(cols[c].Key) != null) hit++;
            }

            int missing = canon.Columns.Count - hit;
            int extra = cols.Count - hit;
            score = hit * 4 - missing * 3 - extra * 2 + (exact ? 1000 : 0);

            int required = Math.Max(1, (canon.Columns.Count * 3) / 5);
            return hit >= required;
        }

        private static void ResolveColumns(GridTable grid, TableModel canon, out List<ColumnModel> columns,
                                           out int headerRows, out int dataStart, out bool exact, out bool byTemplate)
        {
            headerRows = GridShape.DetectHeaderRows(grid);
            dataStart = GridShape.DetectDataStart(grid, headerRows);
            List<ColumnModel> own = GridShape.Columns(grid, headerRows, dataStart);

            List<ColumnModel> hinted = GridShape.Columns(grid, canon.HeaderRowCount, canon.DataStart);

            if (hinted.Count > 0 && CountHits(hinted, canon) > CountHits(own, canon))
            {
                columns = hinted;
                headerRows = canon.HeaderRowCount;
                dataStart = canon.DataStart;
                byTemplate = true;
            }
            else
            {
                columns = own;
                byTemplate = false;
            }
            exact = SetsEqual(columns, canon);
        }

        private static int CountHits(List<ColumnModel> cols, TableModel canon)
        {
            int hit = 0;
            List<string> seen = new List<string>();
            for (int i = 0; i < cols.Count; i++)
            {
                if (cols[i].Key.Length == 0) continue;
                if (seen.Contains(cols[i].Key)) continue;
                if (canon.FindColumn(cols[i].Key) != null) hit++;
                seen.Add(cols[i].Key);
            }
            return hit;
        }

        private static bool SetsEqual(List<ColumnModel> cols, TableModel canon)
        {
            if (cols.Count != canon.Columns.Count) return false;
            return CountHits(cols, canon) == canon.Columns.Count;
        }

        private static SourceRef TableRef(GridTable grid, string text)
        {
            return SourceRef.OfTable(grid.BodyIndex).WithText(text);
        }

        private static void ReadTable(GridTable grid, TableModel canon, TemplateModel template, ZoneReading zone,
                                      IDictionary<string, string> rowBindings, StringBuilder structHash)
        {
            List<ColumnModel> cols;
            int hr;
            int ds;
            bool exact;
            bool byTemplate;
            ResolveColumns(grid, canon, out cols, out hr, out ds, out exact, out byTemplate);

            bool columnsCovered = exact;
            if (!exact)
            {
                if (IsUnnamedGridOnly(cols, canon))
                {
                    // Every graph of the blank is found by its heading; the report has only an extra grid column
                    // without a heading (a wider section band). Accepted only if that column carries no values.
                    columnsCovered = true;
                }
                else
                {
                    zone.Issues.Add(Severity.Warning, "columns-differ",
                        canon.TableKey + ": набор колонок отличается от утверждённого шаблона " +
                        "(совпало " + CountHits(cols, canon) + " из " + canon.Columns.Count + "). " +
                        "Совпавшие колонки читаются, остальные изолируются.", zone.FileName, SourceRef.OfTable(grid.BodyIndex));
                }
            }

            grid.PropagateVerticalMerges();

            if (columnsCovered && !exact)
            {
                CheckUnnamedColumns(grid, cols, hr, canon.TableKey, zone);
            }

            // canonical column key -> report grid column (unambiguous only)
            Dictionary<string, int> columnMap = new Dictionary<string, int>();
            for (int c = 0; c < cols.Count; c++)
            {
                string key = cols[c].Key;
                if (key.Length == 0) continue;
                if (canon.FindColumn(key) == null)
                {
                    if (!zone.ExtraColumns.Contains(key))
                    {
                        zone.ExtraColumns.Add(key);
                        zone.ExtraColumnRefs.Add(TableRef(grid, "лишняя колонка «" + key + "» (в бланке её нет)"));
                    }
                    continue;
                }
                if (columnMap.ContainsKey(key))
                {
                    zone.Issues.Add(Severity.Error, "column-ambiguous",
                        canon.TableKey + ": колонка «" + cols[c].Display + "» встречается в отчёте дважды — " +
                        "перестановка неоднозначна", zone.FileName, SourceRef.OfTable(grid.BodyIndex));
                    continue;
                }
                columnMap[key] = cols[c].GridStart;
            }

            for (int c = 0; c < canon.Columns.Count; c++)
            {
                ColumnModel cc = canon.Columns[c];
                if (!columnMap.ContainsKey(cc.Key))
                {
                    if (!zone.MissingColumns.Contains(cc.Key))
                    {
                        zone.MissingColumns.Add(cc.Key);
                        zone.MissingColumnRefs.Add(TableRef(grid, "в отчёте нет колонки «" + cc.Key + "»"));
                    }
                }
            }

            List<RowShape> shapes = GridShape.Rows(grid, hr, ds, false);
            AddBandTrailers(grid, hr, canon.TableKey, zone);
            Dictionary<string, string> totalAliases = ResolveTotalAliases(canon, shapes, columnsCovered, zone);
            Dictionary<string, RowShape> byKey = new Dictionary<string, RowShape>();
            for (int i = 0; i < shapes.Count; i++)
            {
                if (shapes[i].Key.Length == 0) continue;
                if (!byKey.ContainsKey(shapes[i].Key)) byKey[shapes[i].Key] = shapes[i];
            }

            Dictionary<string, RowModel> matched = new Dictionary<string, RowModel>();
            for (int i = 0; i < shapes.Count; i++)
            {
                RowShape shape = shapes[i];
                RowModel canonRow = canon.FindRow(shape.Key);

                string aliasTarget;
                if (canonRow == null && totalAliases.TryGetValue(shape.Key, out aliasTarget))
                {
                    canonRow = canon.FindRow(aliasTarget);
                }

                if (canonRow == null && rowBindings != null)
                {
                    string target;
                    if (rowBindings.TryGetValue(shape.Key, out target) && target != null && target.Length > 0)
                    {
                        canonRow = canon.FindRow(target);
                    }
                }

                if (canonRow == null)
                {
                    int unmatchedBefore = zone.UnmatchedRows.Count;
                    if (!zone.UnmatchedRows.ContainsKey(shape.Key) && (shape.HasLabel || HasAnyText(shape)))
                    {
                        if (shape.HasLabel)
                        {
                            zone.UnmatchedRows[shape.Key] = shape.DisplayPath;
                            AddTrailingNumberDiagnostic(canon, shape, zone);
                        }
                        else
                        {
                            zone.UnmatchedRows[shape.Key] = "<строка без подписи>";
                            zone.Issues.Add(Severity.Error, "unlabeled-row",
                                canon.TableKey + ": строка с числами без подписи не сопоставлена с бланком " +
                                "и не может быть прочитана однозначно", zone.FileName, SourceRef.OfRow(shape.GridRow));
                        }
                    }
                    if (zone.UnmatchedRows.Count > unmatchedBefore)
                    {
                        string detail = UnmatchedDetail(shape, hr, ds, byTemplate);
                        zone.UnmatchedDetails.Add(detail);
                        zone.UnmatchedSources.Add(SourceRef.OfRow(shape.GridRow).WithText(detail));
                    }
                    AddUnmatchedOrphans(canon, shape, cols, zone);
                    continue;
                }

                if (matched.ContainsKey(canonRow.Key))
                {
                    // Two report rows resolve to one template row (labels that differ only by spaces or
                    // punctuation, or a repeated label). Neither may be dropped silently: block the zone.
                    zone.Issues.Add(Severity.Error, "row-collision",
                        canon.TableKey + ": две строки отчёта совпадают с одной строкой шаблона «" +
                        shape.DisplayPath + "» — нельзя однозначно сопоставить", zone.FileName, SourceRef.OfRow(shape.GridRow));
                    continue;
                }
                matched[canonRow.Key] = canonRow;

                ReadRowCells(canon, canonRow, shape, columnMap, cols, zone);
            }

            for (int r = 0; r < canon.Rows.Count; r++)
            {
                RowModel canonRow = canon.Rows[r];
                if (matched.ContainsKey(canonRow.Key)) continue;

                string note = "строка отсутствует в отчёте";
                int below = CountRowsBelow(canon, canonRow.Key);
                if (below > 0)
                {
                    // A total without its row: the rows under it cannot be checked against it.
                    note = "в отчёте нет строки-итога «" + canonRow.DisplayPath + "»; от неё зависят " +
                           below.ToString(CultureInfo.InvariantCulture) + " строк(и) ниже. " +
                           "Итог не подставляется и не вычисляется из дочерних строк.";
                }
                AddMissingRow(zone, canon, canonRow, ValueState.MissingRow, note, SourceRef.OfTable(grid.BodyIndex));
            }

            structHash.Append(canon.TableKey).Append(':');
            for (int c = 0; c < cols.Count; c++) structHash.Append(cols[c].Key).Append('|');
            structHash.Append('#');
            for (int i = 0; i < shapes.Count; i++)
            {
                string identity;
                structHash.Append(totalAliases.TryGetValue(shapes[i].Key, out identity) ? identity : shapes[i].Key).Append('|');
            }
            structHash.Append(';');
        }

        /// <summary>
        /// Rows of the template that lie under the given row (its children, grandchildren, ...). Found by the
        /// key: a child's key is the parent's key followed by '|'. The key is the identity, not the position.
        /// </summary>
        public static int CountRowsBelow(TableModel canon, string key)
        {
            if (string.IsNullOrEmpty(key)) return 0;
            string prefix = key + "|";
            int n = 0;
            for (int i = 0; i < canon.Rows.Count; i++)
            {
                if (canon.Rows[i].Key.StartsWith(prefix, StringComparison.Ordinal)) n++;
            }
            return n;
        }

        /// <summary>The key without its trailing digits: «ВСЕГОСТСТ105-107УКРФ0» gives «ВСЕГОСТСТ105-107УКРФ».</summary>
        public static string WithoutTrailingDigits(string key)
        {
            if (string.IsNullOrEmpty(key)) return string.Empty;
            int end = key.Length;
            while (end > 0 && key[end - 1] >= '0' && key[end - 1] <= '9') end--;
            return key.Substring(0, end);
        }

        /// <summary>
        /// A report row whose label is a template label followed by a number («Всего (…) 0») is NOT matched and
        /// NOT repaired: the number may be a real value that sits in the label cell. The zone is blocked with
        /// the exact diagnosis instead.
        /// </summary>
        private static void AddTrailingNumberDiagnostic(TableModel canon, RowShape shape, ZoneReading zone)
        {
            string twin = WithoutTrailingDigits(shape.Key);
            if (twin.Length == 0 || twin.Length == shape.Key.Length) return;
            if (canon.FindRow(twin) == null) return;

            string number = shape.Key.Substring(twin.Length);
            zone.Issues.Add(Severity.Error, "label-number",
                "строка «" + shape.DisplayPath + "»: после названия строки бланка в ячейке подписи стоит число «" +
                number + "». Строка не сопоставлена. Число автоматически не отбрасывается: если это значение " +
                "показателя, оно должно стоять в ячейке значения; если опечатка в подписи, исправьте подпись.",
                zone.FileName, SourceRef.OfRow(shape.GridRow));
        }

        /// <summary>True when the report's columns are exactly the blank's graphs plus grid columns with no heading.</summary>
        private static bool IsUnnamedGridOnly(List<ColumnModel> cols, TableModel canon)
        {
            int named = 0;
            int unnamed = 0;
            HashSet<string> seen = new HashSet<string>();
            for (int c = 0; c < cols.Count; c++)
            {
                string key = cols[c].Key;
                if (key.Length == 0)
                {
                    unnamed++;
                    continue;
                }
                if (canon.FindColumn(key) == null) return false;   // an extra named graph: not acceptable
                if (!seen.Add(key)) return false;                   // a graph heading twice: ambiguous
                named++;
            }
            return unnamed > 0 && named == canon.Columns.Count;
        }

        /// <summary>
        /// An extra grid column without a heading may carry no value of its own. A value there would be
        /// ignored silently, so it blocks the zone. A cell that also covers a named graph is that graph's value.
        /// </summary>
        private static void CheckUnnamedColumns(GridTable grid, List<ColumnModel> cols, int headerRows, string tableKey, ZoneReading zone)
        {
            int unnamed = 0;
            List<string> problems = new List<string>();
            HashSet<GridCell> seen = new HashSet<GridCell>();
            for (int c = 0; c < cols.Count; c++)
            {
                if (cols[c].Key.Length > 0) continue;
                unnamed++;

                for (int column = cols[c].GridStart; column <= cols[c].GridEnd; column++)
                {
                    for (int r = headerRows; r < grid.Rows.Count; r++)
                    {
                        GridRow row = grid.Rows[r];
                        if (row.IsBandRow) continue;
                        GridCell cell = row.CellAt(column);
                        if (cell == null || seen.Contains(cell)) continue;
                        string text = TextNorm.Clean(cell.Text);
                        if (text.Length == 0) continue;
                        if (CoversNamedColumn(cell, cols)) continue;
                        seen.Add(cell);
                        // A number here is an isolated value: the row reader records it per field, with its row and
                        // raw value, and it blocks unless that field is confirmed as excluded.
                        if (IsValueText(text)) continue;
                        problems.Add("физическая строка " + (r + 1).ToString(CultureInfo.InvariantCulture) +
                                     ", позиция сетки " + (cell.ColumnStart + 1).ToString(CultureInfo.InvariantCulture) +
                                     ": «" + text + "»");
                    }
                }
            }

            if (problems.Count > 0)
            {
                StringBuilder shown = new StringBuilder();
                for (int i = 0; i < problems.Count && i < 5; i++)
                {
                    if (i > 0) shown.Append("; ");
                    shown.Append(problems[i]);
                }
                zone.Issues.Add(Severity.Error, "unnamed-column-text",
                    tableKey + ": текст в колонке сетки без заголовка (ячеек: " + problems.Count.ToString(CultureInfo.InvariantCulture) +
                    "): " + shown.ToString() + ". Их графа неизвестна — перестановка не выполняется", zone.FileName, SourceRef.OfTable(grid.BodyIndex));
            }
            else if (unnamed > 0)
            {
                zone.Issues.Add(Severity.Info, "grid-column-unnamed",
                    tableKey + ": в сетке отчёта лишняя колонка без заголовка (" + unnamed.ToString(CultureInfo.InvariantCulture) +
                    "); текста в ней нет, все графы бланка найдены по заголовкам", zone.FileName);
            }
        }

        /// <summary>The section 3.2 themes list, recognised by its first heading («Название темы»).</summary>
        private static bool CoversNamedColumn(GridCell cell, List<ColumnModel> cols)
        {
            for (int c = 0; c < cols.Count; c++)
            {
                if (cols[c].Key.Length == 0) continue;
                if (Intersects(cols[c], cell)) return true;
            }
            return false;
        }

        private static bool HasAnyText(RowShape shape)
        {
            for (int i = 0; i < shape.DataCells.Count; i++)
            {
                if (TextNorm.Clean(shape.DataCells[i].Text).Length > 0) return true;
            }
            return false;
        }

        private static bool IsThemesTableHeader(GridTable grid)
        {
            for (int r = 0; r < Math.Min(2, grid.Rows.Count); r++)
            {
                GridRow row = grid.Rows[r];
                if (row.Cells.Count == 0) continue;
                if (TextNorm.Key(row.Cells[0].Text).StartsWith("НАЗВАНИЕТЕМ", StringComparison.Ordinal)) return true;
            }
            return false;
        }

        /// <summary>
        /// Total rows that the report writes differently from the blank, resolved only when the proof is complete:
        ///  • the label is the known total plus exactly one trailing «0» («Всего (…)0»): the 0 is NOT moved into
        ///    the numbers; or
        ///  • the total has no label and is the first row of its block (the only unlabelled row there).
        /// In both cases the block, every graph and the full set of child rows must agree with the blank,
        /// and the total row must carry at least one number of its own. The total is never computed from its children.
        /// Returns report key → canonical key for the total and for every child row.
        /// </summary>
        private static Dictionary<string, string> ResolveTotalAliases(TableModel canon, List<RowShape> shapes, bool columnsCovered, ZoneReading zone)
        {
            Dictionary<string, string> aliases = new Dictionary<string, string>();
            if (!columnsCovered) return aliases;

            HashSet<string> reportKeys = new HashSet<string>();
            for (int i = 0; i < shapes.Count; i++) reportKeys.Add(shapes[i].Key);

            for (int a = 0; a < canon.Rows.Count; a++)
            {
                RowModel anchor = canon.Rows[a];
                int bar = anchor.Key.IndexOf('|');
                if (bar <= 0 || anchor.Key.IndexOf('|', bar + 1) >= 0) continue;   // a row directly under a block only
                if (!anchor.Key.Substring(bar + 1).StartsWith("ВСЕГО", StringComparison.Ordinal)) continue;
                if (reportKeys.Contains(anchor.Key)) continue;                       // the total is present as it is

                string block = anchor.Key.Substring(0, bar);
                string canonPrefix = anchor.Key + "|";
                HashSet<string> canonRest = new HashSet<string>();
                for (int r = 0; r < canon.Rows.Count; r++)
                {
                    if (canon.Rows[r].Key.StartsWith(canonPrefix, StringComparison.Ordinal))
                    {
                        canonRest.Add(canon.Rows[r].Key.Substring(canonPrefix.Length));
                    }
                }
                if (canonRest.Count == 0) continue;

                RowShape total = null;
                string mode;
                int zeroCount = 0;
                for (int i = 0; i < shapes.Count; i++)
                {
                    if (shapes[i].Key == anchor.Key + "0")
                    {
                        total = shapes[i];
                        zeroCount++;
                    }
                }

                if (zeroCount > 1) continue;
                if (zeroCount == 1)
                {
                    mode = "zero";
                }
                else
                {
                    mode = "unlabeled";
                    RowShape firstInBlock = null;
                    int unlabelledInBlock = 0;
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        string key = shapes[i].Key;
                        if (!key.StartsWith(block + "|", StringComparison.Ordinal)) continue;
                        if (firstInBlock == null) firstInBlock = shapes[i];
                        if (key.StartsWith(block + "|<БЕЗ ПОДПИСИ>", StringComparison.Ordinal))
                        {
                            unlabelledInBlock++;
                            if (total == null) total = shapes[i];
                        }
                    }
                    if (unlabelledInBlock != 1 || firstInBlock != total) continue;
                }

                // Graphs: the total row has exactly the blank's cells and at least one number of its own.
                if (total.DataCells.Count != anchor.Cells.Count) continue;
                bool anyNumber = false;
                for (int c = 0; c < total.DataCells.Count; c++)
                {
                    long ignored;
                    bool pair;
                    if (TextNorm.TryParseReportValue(total.DataCells[c].Text, out ignored, out pair)) anyNumber = true;
                }
                if (!anyNumber) continue;

                // Children: the same set of rows as under the total in the blank, nothing extra.
                string childBase = mode == "zero" ? total.Key + "|" : block + "|";
                HashSet<string> seen = new HashSet<string>();
                List<KeyValuePair<string, string>> children = new List<KeyValuePair<string, string>>();
                bool complete = true;
                for (int i = 0; i < shapes.Count && complete; i++)
                {
                    string key = shapes[i].Key;
                    if (object.ReferenceEquals(shapes[i], total)) continue;
                    if (!key.StartsWith(childBase, StringComparison.Ordinal)) continue;
                    if (key.IndexOf("<БЕЗ ПОДПИСИ>", StringComparison.Ordinal) >= 0) { complete = false; break; }

                    string rest = key.Substring(childBase.Length);
                    if (!canonRest.Contains(rest) || !seen.Add(rest)) { complete = false; break; }
                    if (canon.FindRow(key) != null) { complete = false; break; }   // would collide with a direct match
                    children.Add(new KeyValuePair<string, string>(key, anchor.Key + "|" + rest));
                }
                if (!complete || seen.Count != canonRest.Count) continue;

                aliases[total.Key] = anchor.Key;
                for (int i = 0; i < children.Count; i++) aliases[children[i].Key] = children[i].Value;

                if (mode == "zero")
                {
                    zone.Issues.Add(Severity.Info, "label-zero-normalized",
                        canon.TableKey + ": строка «" + total.DisplayPath + "» — в подписи после точного названия «" +
                        anchor.DisplayPath + "» стоит цифра 0. Она НЕ переносится в показатели. Строка сопоставлена по блоку, " +
                        "графам и всем " + canonRest.Count.ToString(CultureInfo.InvariantCulture) +
                        " дочерним строкам; итог не вычисляется.", zone.FileName);
                }
                else
                {
                    zone.Issues.Add(Severity.Info, "total-unlabeled-mapped",
                        canon.TableKey + ": строка итога без подписи в блоке «" + anchor.Block + "» сопоставлена с «" +
                        anchor.DisplayPath + "» по блоку, графам и полному набору " + canonRest.Count.ToString(CultureInfo.InvariantCulture) +
                        " дочерних строк. Числа читаются из ячеек отчёта; итог не вычисляется из дочерних строк.", zone.FileName);
                }
            }
            return aliases;
        }

        private static void ReadRowCells(TableModel canon, RowModel canonRow, RowShape shape,
                                         Dictionary<string, int> columnMap, List<ColumnModel> cols, ZoneReading zone)
        {
            // Report cells grouped by the set of canonical column keys they physically cover. A cell is tied to a
            // canonical position only through the graphs it covers; nothing is matched by position or by guess.
            Dictionary<string, List<GridCell>> byKeySet = new Dictionary<string, List<GridCell>>();
            List<string> reportKeys = new List<string>();

            for (int i = 0; i < shape.DataCells.Count; i++)
            {
                GridCell cell = shape.DataCells[i];
                List<string> keys = new List<string>();
                for (int c = 0; c < cols.Count; c++)
                {
                    if (!Intersects(cols[c], cell)) continue;
                    string key = cols[c].Key;
                    if (key.Length == 0) continue;
                    if (columnMap.ContainsKey(key)) keys.Add(key);
                }

                string setKey = string.Join(" + ", keys.ToArray());
                if (setKey.Length == 0)
                {
                    // Covers no graph of the blank: a number here is isolated. Recorded, never assigned to a graph.
                    // Label text in a label area is not a value and is ignored, as before.
                    string raw = TextNorm.Clean(cell.Text);
                    if (IsValueText(raw)) AddIsolated(canon, canonRow, cell, raw, zone);
                    continue;
                }

                List<GridCell> list;
                if (!byKeySet.TryGetValue(setKey, out list))
                {
                    list = new List<GridCell>();
                    byKeySet[setKey] = list;
                    reportKeys.Add(setKey);
                }
                list.Add(cell);
            }

            HashSet<string> canonKeys = new HashSet<string>(StringComparer.Ordinal);
            for (int i = 0; i < canonRow.Cells.Count; i++) canonKeys.Add(canonRow.Cells[i].ColumnKey);

            // Physical cells that the segment rule proves to be one-to-one with the blank's graphs.
            Dictionary<CellModel, GridCell> segmentPairs = new Dictionary<CellModel, GridCell>();
            HashSet<CellModel> shiftPairs = new HashSet<CellModel>();
            HashSet<GridCell> claimed = new HashSet<GridCell>();
            MapByComponents(canon, canonRow, shape, cols, segmentPairs, shiftPairs, claimed, zone);
            MapBySegments(canon, canonRow, shape, cols, byKeySet, reportKeys, canonKeys, segmentPairs, claimed, zone);

            for (int i = 0; i < canonRow.Cells.Count; i++)
            {
                CellModel canonCell = canonRow.Cells[i];
                string setKey = canonCell.ColumnKey;

                List<string> missingCols = new List<string>();
                for (int c = 0; c < canonCell.Columns.Count; c++)
                {
                    if (!columnMap.ContainsKey(canonCell.Columns[c].Key)) missingCols.Add(canonCell.Columns[c].Key);
                }

                if (missingCols.Count == canonCell.Columns.Count)
                {
                    AddMissingCell(zone, canon, canonRow, canonCell, ValueState.MissingColumn, "колонки нет в отчёте",
                                   SourceRef.OfRow(shape.GridRow));
                    continue;
                }

                GridCell paired;
                if (segmentPairs.TryGetValue(canonCell, out paired))
                {
                    CellReading seg = ReadValue(canon, canonRow, canonCell, paired);
                    string how = shiftPairs.Contains(canonCell)
                        ? "физические границы шапки и данных различаются; сопоставлено по порядку внутри совпадающего диапазона"
                        : "физические ячейки разбиты иначе, чем объединения шаблона; сопоставлено по порядку внутри сегмента";
                    seg.Note = (seg.Note.Length > 0 ? seg.Note + "; " : string.Empty) + how;
                    zone.Cells.Add(seg);
                    continue;
                }

                List<GridCell> cellsAt;
                if (byKeySet.TryGetValue(setKey, out cellsAt))
                {
                    if (canonCell.StructuralNa)
                    {
                        CellReading na = MakeReading(canon, canonRow, canonCell, cellsAt[0], ValueState.StructuralNa);
                        na.Note = canonCell.NaReason;
                        na.Raw = cellsAt[0].Text;
                        zone.Cells.Add(na);
                    }
                    else
                    {
                        zone.Cells.Add(ReadPosition(canon, canonRow, canonCell, cellsAt));
                    }
                    continue;
                }

                if (canonCell.StructuralNa)
                {
                    AddMissingCell(zone, canon, canonRow, canonCell, ValueState.MergeMismatch,
                        "в отчёте это объединение разбито на отдельные ячейки",
                                       SourceRef.OfRow(shape.GridRow));
                    continue;
                }

                bool allColumnsPresent = missingCols.Count == 0;
                if (allColumnsPresent)
                {
                    zone.Cells.Add(MergeDiagnosis(canon, canonRow, canonCell, shape, cols));
                    continue;
                }
                AddMissingCell(zone, canon, canonRow, canonCell, ValueState.MissingCell, "ячейки нет в отчёте",
                                   SourceRef.OfRow(shape.GridRow));
            }

            for (int i = 0; i < reportKeys.Count; i++)
            {
                bool mapped = false;
                for (int r = 0; r < canonRow.Cells.Count; r++)
                {
                    if (string.Equals(canonRow.Cells[r].ColumnKey, reportKeys[i], StringComparison.Ordinal)) { mapped = true; break; }
                }
                if (mapped) continue;

                List<GridCell> orphanCells;
                if (!byKeySet.TryGetValue(reportKeys[i], out orphanCells)) continue;
                if (AllClaimed(orphanCells, claimed)) continue;

                CellReading reading = new CellReading();
                reading.TableKey = canon.TableKey;
                reading.RowKey = canonRow.Key;
                reading.RowDisplay = canonRow.DisplayPath;
                reading.ColumnKey = reportKeys[i];
                reading.ColumnDisplay = reportKeys[i];
                reading.FieldKey = canon.TableKey + "|" + canonRow.Key + "|" + reportKeys[i];
                reading.Raw = TextNorm.Clean(orphanCells[0].Text);
                reading.Source = SourceRef.OfCell(orphanCells[0]);
                reading.State = ValueState.Unmapped;
                reading.Note = "в отчёте есть значение в позиции, которой нет в утверждённом шаблоне";
                if (reading.Raw.Length > 0) zone.Cells.Add(reading);
            }

        }

        private static bool AllClaimed(List<GridCell> cells, HashSet<GridCell> claimed)
        {
            for (int i = 0; i < cells.Count; i++)
            {
                if (!claimed.Contains(cells[i])) return false;
            }
            return true;
        }

        /// <summary>The only report column with this key, or null (absent or ambiguous).</summary>
        private static ColumnModel FindReportColumn(List<ColumnModel> cols, string key)
        {
            ColumnModel found = null;
            for (int c = 0; c < cols.Count; c++)
            {
                if (!string.Equals(cols[c].Key, key, StringComparison.Ordinal)) continue;
                if (found != null) return null;
                found = cols[c];
            }
            return found;
        }

        /// <summary>
        /// A canonical cell that has no direct match and whose columns all exist in the report.
        /// </summary>
        private static bool IsSegmentCandidate(CellModel cell, Dictionary<string, List<GridCell>> byKeySet, List<ColumnModel> cols)
        {
            if (cell.StructuralNa || cell.Columns.Count == 0) return false;
            if (byKeySet.ContainsKey(cell.ColumnKey)) return false;
            for (int c = 0; c < cell.Columns.Count; c++)
            {
                if (FindReportColumn(cols, cell.Columns[c].Key) == null) return false;
            }
            return true;
        }

        private sealed class HeaderPiece
        {
            public int Index;            // position of the blank cell in its row
            public CellModel Cell;
            public int Start;
            public int End;
            public bool Single;          // the blank cell holds exactly this one graph and is not structural
        }

        private static int FindRoot(int[] parent, int x)
        {
            while (parent[x] != x) x = parent[x];
            return x;
        }

        /// <summary>
        /// Shifted boundaries. The blank's graphs (their heading intervals in report grid positions) and the physical
        /// cells of the row are joined into connected components by overlap, so a physical cell that straddles two
        /// headings is kept together with both of them. A component is paired only when the proof is complete:
        ///  • at least two graphs, each a single-graph blank position, in blank order equal to their physical order;
        ///  • the heading intervals tile one range with no gaps, and the physical cells tile the same range with no gaps;
        ///  • exactly as many physical cells as graphs, so each cell is paired with exactly one graph, in order.
        /// Any other component is not paired: its cells stay on the existing rules, which block them with a listing.
        /// </summary>
        private static void MapByComponents(TableModel canon, RowModel canonRow, RowShape shape, List<ColumnModel> cols,
                                            Dictionary<CellModel, GridCell> pairs, HashSet<CellModel> shiftPairs,
                                            HashSet<GridCell> claimed, ZoneReading zone)
        {
            List<HeaderPiece> heads = new List<HeaderPiece>();
            for (int i = 0; i < canonRow.Cells.Count; i++)
            {
                CellModel cell = canonRow.Cells[i];
                for (int c = 0; c < cell.Columns.Count; c++)
                {
                    ColumnModel rc = FindReportColumn(cols, cell.Columns[c].Key);
                    if (rc == null) continue;
                    HeaderPiece piece = new HeaderPiece();
                    piece.Index = i;
                    piece.Cell = cell;
                    piece.Start = rc.GridStart;
                    piece.End = rc.GridEnd;
                    piece.Single = cell.Columns.Count == 1 && !cell.StructuralNa;
                    heads.Add(piece);
                }
            }

            List<GridCell> data = shape.DataCells;
            int h = heads.Count;
            int n = h + data.Count;
            if (h < 2 || data.Count < 2) return;

            int[] parent = new int[n];
            for (int i = 0; i < n; i++) parent[i] = i;
            for (int a = 0; a < n; a++)
            {
                for (int b = a + 1; b < n; b++)
                {
                    int sa; int ea; int sb; int eb;
                    if (a < h) { sa = heads[a].Start; ea = heads[a].End; } else { sa = data[a - h].ColumnStart; ea = data[a - h].ColumnEnd; }
                    if (b < h) { sb = heads[b].Start; eb = heads[b].End; } else { sb = data[b - h].ColumnStart; eb = data[b - h].ColumnEnd; }
                    if (ea < sb || eb < sa) continue;
                    int ra = FindRoot(parent, a);
                    int rb = FindRoot(parent, b);
                    if (ra != rb) parent[rb] = ra;
                }
            }

            // Components in order of their first member.
            List<int> roots = new List<int>();
            Dictionary<int, List<int>> members = new Dictionary<int, List<int>>();
            for (int i = 0; i < n; i++)
            {
                int root = FindRoot(parent, i);
                List<int> list;
                if (!members.TryGetValue(root, out list))
                {
                    list = new List<int>();
                    members[root] = list;
                    roots.Add(root);
                }
                list.Add(i);
            }

            for (int r = 0; r < roots.Count; r++)
            {
                List<HeaderPiece> ch = new List<HeaderPiece>();
                List<GridCell> cd = new List<GridCell>();
                List<int> list = members[roots[r]];
                for (int m = 0; m < list.Count; m++)
                {
                    if (list[m] < h) ch.Add(heads[list[m]]);
                    else cd.Add(data[list[m] - h]);
                }
                if (ch.Count < 2 || ch.Count != cd.Count) continue;

                ch.Sort(delegate (HeaderPiece x, HeaderPiece y) { return x.Start.CompareTo(y.Start); });
                cd.Sort(delegate (GridCell x, GridCell y) { return x.ColumnStart.CompareTo(y.ColumnStart); });

                bool ok = true;
                for (int k = 0; k < ch.Count && ok; k++)
                {
                    if (!ch[k].Single) ok = false;
                    else if (k > 0 && ch[k].Index <= ch[k - 1].Index) ok = false;        // blank order must equal physical order
                    else if (k > 0 && ch[k].Start != ch[k - 1].End + 1) ok = false;      // headings tile with no gaps
                    else if (claimed.Contains(cd[k])) ok = false;
                }
                if (!ok) continue;

                int s = ch[0].Start;
                int e = ch[ch.Count - 1].End;
                if (cd[0].ColumnStart != s || cd[cd.Count - 1].ColumnEnd != e) continue;
                for (int k = 1; k < cd.Count; k++)
                {
                    if (cd[k].ColumnStart != cd[k - 1].ColumnEnd + 1) { ok = false; break; }
                }
                if (!ok) continue;

                // Identical boundaries are already paired one by one by heading: nothing shifted, nothing to add here.
                bool identical = true;
                for (int k = 0; k < ch.Count; k++)
                {
                    if (cd[k].ColumnStart != ch[k].Start || cd[k].ColumnEnd != ch[k].End) identical = false;
                }
                if (identical) continue;

                for (int k = 0; k < ch.Count; k++)
                {
                    pairs[ch[k].Cell] = cd[k];
                    shiftPairs.Add(ch[k].Cell);
                    claimed.Add(cd[k]);
                }

                zone.Issues.Add(Severity.Info, "shift-order-mapped",
                    canon.TableKey + ": строка «" + canonRow.DisplayPath + "»: границы шапки и физических ячеек различаются; " +
                    ch.Count.ToString(CultureInfo.InvariantCulture) + " граф и " +
                    cd.Count.ToString(CultureInfo.InvariantCulture) + " физических ячеек в диапазоне гр. " +
                    (s + 1).ToString(CultureInfo.InvariantCulture) + "-" + (e + 1).ToString(CultureInfo.InvariantCulture) +
                    " сопоставлены по порядку (" + ListCells(cd) + ")", zone.FileName);
            }
        }

        /// <summary>
        /// Segment rule. Inside a bounded run of blank cells that have no direct match, the report's physical cells
        /// are paired with the blank's cells by header order, but only when the proof is complete:
        ///  • the blank's cells of the run tile one grid range with no gaps, and it holds no unnamed positions;
        ///  • every physical cell overlapping that range lies inside it, and there are exactly as many of them
        ///    as the blank's cells, tiling the same range (the segment boundaries are the same);
        /// The row must already be verified by its key (this is called only for matched rows). Otherwise nothing
        /// is paired and the cells stay blocked with their physical listing.
        /// </summary>
        private static void MapBySegments(TableModel canon, RowModel canonRow, RowShape shape, List<ColumnModel> cols,
                                          Dictionary<string, List<GridCell>> byKeySet, List<string> reportKeys,
                                          HashSet<string> canonKeys, Dictionary<CellModel, GridCell> pairs,
                                          HashSet<GridCell> claimed, ZoneReading zone)
        {
            List<GridCell> leftovers = new List<GridCell>();
            for (int i = 0; i < reportKeys.Count; i++)
            {
                if (canonKeys.Contains(reportKeys[i])) continue;
                List<GridCell> group;
                if (byKeySet.TryGetValue(reportKeys[i], out group) && group.Count == 1) leftovers.Add(group[0]);
            }
            if (leftovers.Count == 0) return;
            leftovers.Sort(delegate (GridCell a, GridCell b) { return a.ColumnStart.CompareTo(b.ColumnStart); });

            int i2 = 0;
            while (i2 < canonRow.Cells.Count)
            {
                if (pairs.ContainsKey(canonRow.Cells[i2]) || !IsSegmentCandidate(canonRow.Cells[i2], byKeySet, cols)) { i2++; continue; }

                List<CellModel> run = new List<CellModel>();
                while (i2 < canonRow.Cells.Count && !pairs.ContainsKey(canonRow.Cells[i2]) && IsSegmentCandidate(canonRow.Cells[i2], byKeySet, cols))
                {
                    run.Add(canonRow.Cells[i2]);
                    i2++;
                }
                TryMapSegment(canon, canonRow, shape, cols, run, leftovers, pairs, claimed, zone);
            }
        }

        private static void TryMapSegment(TableModel canon, RowModel canonRow, RowShape shape, List<ColumnModel> cols,
                                          List<CellModel> run, List<GridCell> leftovers,
                                          Dictionary<CellModel, GridCell> pairs, HashSet<GridCell> claimed, ZoneReading zone)
        {
            // Range of every blank cell of the run, in report grid positions.
            List<int> starts = new List<int>();
            List<int> ends = new List<int>();
            int start = int.MaxValue;
            int end = int.MinValue;
            int namedTotal = 0;
            for (int k = 0; k < run.Count; k++)
            {
                int s = int.MaxValue;
                int e = int.MinValue;
                for (int c = 0; c < run[k].Columns.Count; c++)
                {
                    ColumnModel rc = FindReportColumn(cols, run[k].Columns[c].Key);
                    if (rc == null) return;
                    if (rc.GridStart < s) s = rc.GridStart;
                    if (rc.GridEnd > e) e = rc.GridEnd;
                }
                starts.Add(s);
                ends.Add(e);
                namedTotal += run[k].Columns.Count;
                if (s < start) start = s;
                if (e > end) end = e;
            }

            // The blank's cells tile the range in order, with no gaps.
            if (starts[0] != start) return;
            for (int k = 1; k < run.Count; k++)
            {
                if (starts[k] != ends[k - 1] + 1) return;
            }
            if (ends[run.Count - 1] != end) return;

            // No unnamed report positions inside the range, and exactly the run's graphs inside it.
            int inside = 0;
            for (int c = 0; c < cols.Count; c++)
            {
                if (cols[c].GridEnd < start || cols[c].GridStart > end) continue;
                if (cols[c].Key.Length == 0) return;
                inside++;
            }
            if (inside != namedTotal) return;

            // Every physical cell that touches the range must be an unclaimed leftover lying entirely inside it.
            List<GridCell> seg = new List<GridCell>();
            for (int l = 0; l < leftovers.Count; l++)
            {
                GridCell g = leftovers[l];
                if (g.ColumnEnd < start || g.ColumnStart > end) continue;
                if (g.ColumnStart < start || g.ColumnEnd > end) return;   // crosses the boundary: no proof
                if (claimed.Contains(g)) return;
                seg.Add(g);
            }
            for (int d = 0; d < shape.DataCells.Count; d++)
            {
                GridCell dc = shape.DataCells[d];
                if (dc.ColumnEnd < start || dc.ColumnStart > end) continue;
                if (!seg.Contains(dc)) return;
            }

            // Same count, tiling the same range, in order.
            if (seg.Count != run.Count) return;
            seg.Sort(delegate (GridCell a, GridCell b) { return a.ColumnStart.CompareTo(b.ColumnStart); });
            if (seg[0].ColumnStart != start) return;
            for (int k = 1; k < seg.Count; k++)
            {
                if (seg[k].ColumnStart != seg[k - 1].ColumnEnd + 1) return;
            }
            if (seg[seg.Count - 1].ColumnEnd != end) return;

            for (int k = 0; k < run.Count; k++)
            {
                pairs[run[k]] = seg[k];
                claimed.Add(seg[k]);
            }

            zone.Issues.Add(Severity.Info, "segment-order-mapped",
                canon.TableKey + ": строка «" + canonRow.DisplayPath + "»: " + run.Count.ToString(CultureInfo.InvariantCulture) +
                " физических ячеек и " + run.Count.ToString(CultureInfo.InvariantCulture) +
                " граф сегмента совпадают по границам; сопоставлено по порядку заголовков", zone.FileName);
        }

        /// <summary>Physical cells as «гр. N-M «текст»»: grid positions and raw text, for a hand check.</summary>
        private static string ListCells(List<GridCell> cells)
        {
            if (cells.Count == 0) return "физических ячеек нет";
            List<string> parts = new List<string>();
            for (int i = 0; i < cells.Count; i++)
            {
                GridCell cell = cells[i];
                string text = TextNorm.Clean(cell.Text);
                if (text.Length > 24) text = text.Substring(0, 24) + "...";
                string span = (cell.ColumnStart + 1).ToString(CultureInfo.InvariantCulture);
                if (cell.ColumnSpan > 1) span += "-" + (cell.ColumnEnd + 1).ToString(CultureInfo.InvariantCulture);
                parts.Add("гр. " + span + " «" + text + "»");
            }
            return string.Join("; ", parts.ToArray());
        }

        /// <summary>
        /// Full diagnosis of a blank position that the report does not match: the blank's headings, the grid interval
        /// they occupy in the report, the physical cells over that interval with their raw text, whether the outer
        /// boundaries and the counts agree. Nothing is assigned: the position stays blocked.
        /// </summary>
        private static CellReading MergeDiagnosis(TableModel canon, RowModel canonRow, CellModel canonCell,
                                                  RowShape shape, List<ColumnModel> cols)
        {
            CellReading reading = MakeReading(canon, canonRow, canonCell, null, ValueState.MergeMismatch);
            reading.Source = SourceRef.OfRow(shape.GridRow);

            List<string> heads = new List<string>();
            int start = int.MaxValue;
            int end = int.MinValue;
            bool resolved = true;
            for (int c = 0; c < canonCell.Columns.Count; c++)
            {
                heads.Add(canonCell.Columns[c].Display);
                ColumnModel rc = FindReportColumn(cols, canonCell.Columns[c].Key);
                if (rc == null)
                {
                    resolved = false;
                    continue;
                }
                if (rc.GridStart < start) start = rc.GridStart;
                if (rc.GridEnd > end) end = rc.GridEnd;
            }

            List<GridCell> phys = new List<GridCell>();
            string interval = "графы не найдены в отчёте";
            if (resolved)
            {
                interval = "гр. " + (start + 1).ToString(CultureInfo.InvariantCulture) +
                           (end > start ? "-" + (end + 1).ToString(CultureInfo.InvariantCulture) : string.Empty);
                for (int d = 0; d < shape.DataCells.Count; d++)
                {
                    GridCell dc = shape.DataCells[d];
                    if (dc.ColumnEnd < start || dc.ColumnStart > end) continue;
                    phys.Add(dc);
                }
            }

            string verdict = "физических ячеек в этом интервале нет";
            if (phys.Count > 0)
            {
                bool left = phys[0].ColumnStart == start;
                bool right = phys[phys.Count - 1].ColumnEnd == end;
                verdict = "левая граница " + (left ? "совпадает" : "не совпадает") +
                          ", правая " + (right ? "совпадает" : "не совпадает") +
                          ", ячеек бланка " + canonCell.Columns.Count.ToString(CultureInfo.InvariantCulture) +
                          ", физических " + phys.Count.ToString(CultureInfo.InvariantCulture);
                if (left && right && phys.Count == canonCell.Columns.Count)
                {
                    verdict += "; границы и число совпадают, но сегментное правило не доказано: проверьте порядок подписей";
                }
            }

            List<string> raws = new List<string>();
            for (int i = 0; i < phys.Count; i++)
            {
                string raw = TextNorm.Clean(phys[i].Text);
                if (raw.Length > 0) raws.Add(raw);
            }
            reading.Raw = string.Join(" | ", raws.ToArray());
            reading.Note = "бланк: «" + string.Join(" + ", heads.ToArray()) + "» (" + interval + "); " + verdict +
                           "; физические ячейки: " + ListCells(phys);
            return reading;
        }

        /// <summary>The text of one unmatched row: physical row, header/data choice, and its physical cells.</summary>
        private static string UnmatchedDetail(RowShape shape, int headerRows, int dataStart, bool byTemplate)
        {
            string label = shape.HasLabel ? "строка «" + shape.DisplayPath + "»" : "строка без подписи";
            return label + " (физическая строка " + (shape.GridRow.Index + 1).ToString(CultureInfo.InvariantCulture) +
                   ") не сопоставлена с бланком; шапка " + headerRows.ToString(CultureInfo.InvariantCulture) +
                   " стр., данные с гр. " + (dataStart + 1).ToString(CultureInfo.InvariantCulture) +
                   (byTemplate ? " (по бланку)" : " (по отчёту)") + "; ячейки: " + ListCells(shape.DataCells);
        }

        /// <summary>
        /// Cells of a section band that lie beyond the grid. A number there is isolated (row and raw text recorded,
        /// never assigned to a graph); other text there blocks with its exact raw value.
        /// </summary>
        private static void AddBandTrailers(GridTable grid, int headerRows, string tableKey, ZoneReading zone)
        {
            for (int r = headerRows; r < grid.Rows.Count; r++)
            {
                GridRow row = grid.Rows[r];
                if (!row.IsBandRow || row.Cells.Count < 2) continue;

                string band = TextNorm.Clean(row.Cells[0].Text);
                string display = "секционная строка «" + band + "» (физическая строка " +
                                 (row.Index + 1).ToString(CultureInfo.InvariantCulture) + ")";
                string rowKey = "band#r" + (row.Index + 1).ToString(CultureInfo.InvariantCulture);
                for (int c = 1; c < row.Cells.Count; c++)
                {
                    GridCell cell = row.Cells[c];
                    string raw = TextNorm.Clean(cell.Text);
                    if (raw.Length == 0) continue;
                    if (IsValueText(raw))
                    {
                        // Proven by structure: this row is a full-width section band and the cell lies beyond the last
                        // signed graph. It is a markup defect outside the table, not a value: listed, never summed.
                        IgnoredTrailer ignored = new IgnoredTrailer();
                        ignored.FileName = zone.FileName;
                        ignored.TableKey = tableKey;
                        ignored.RowDisplay = display;
                        ignored.Column = cell.ColumnStart;
                        ignored.Raw = raw;
                        zone.IgnoredTrailers.Add(ignored);
                    }
                    else
                    {
                        zone.Issues.Add(Severity.Error, "band-trailer-text",
                            tableKey + ": " + display + ": текст за пределами сетки «" + raw + "» — его графа не определена",
                            zone.FileName, SourceRef.OfRow(row));
                    }
                }
            }
        }

        /// <summary>
        /// One canonical position read from one or more physical cells that cover the same graphs.
        /// A split cell (two physical cells in one graph) is unambiguous when only one of them carries a value;
        /// several values in one graph block the position. Nothing is chosen silently.
        /// </summary>
        private static CellReading ReadPosition(TableModel canon, RowModel canonRow, CellModel canonCell, List<GridCell> cells)
        {
            if (cells.Count == 1) return ReadValue(canon, canonRow, canonCell, cells[0]);

            List<GridCell> filled = new List<GridCell>();
            for (int i = 0; i < cells.Count; i++)
            {
                if (TextNorm.Clean(cells[i].Text).Length > 0) filled.Add(cells[i]);
            }
            if (filled.Count == 0) return ReadValue(canon, canonRow, canonCell, cells[0]);
            if (filled.Count == 1) return ReadValue(canon, canonRow, canonCell, filled[0]);

            CellReading reading = MakeReading(canon, canonRow, canonCell, cells[0], ValueState.MergeMismatch);
            reading.Source = SourceRef.OfRow(cells[0].Row);
            List<string> raws = new List<string>();
            for (int i = 0; i < filled.Count; i++) raws.Add(TextNorm.Clean(filled[i].Text));
            reading.Raw = string.Join(" | ", raws.ToArray());
            reading.Note = "в одной графе несколько ячеек со значениями (" + filled.Count.ToString(CultureInfo.InvariantCulture) +
                           "): блок, выбор не делается; физические ячейки: " + ListCells(cells);
            return reading;
        }

        /// <summary>A value is any text with a digit in it. Plain label text in a label area is not a value.</summary>
        private static bool IsValueText(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return false;
            for (int i = 0; i < raw.Length; i++)
            {
                if (raw[i] >= '0' && raw[i] <= '9') return true;
            }
            return false;
        }

        private static bool Intersects(ColumnModel column, GridCell cell)
        {
            return column.GridEnd >= cell.ColumnStart && column.GridStart <= cell.ColumnEnd;
        }

        private static void AddIsolated(TableModel canon, RowModel canonRow, GridCell cell, string raw, ZoneReading zone)
        {
            AddIsolatedRaw(canon.TableKey, canonRow.Key, canonRow.DisplayPath, cell, raw, zone);
        }

        private static void AddIsolatedRaw(string tableKey, string rowKey, string rowDisplay, GridCell cell, string raw, ZoneReading zone)
        {
            IsolatedCell item = new IsolatedCell();
            item.FileName = zone.FileName;
            item.TableKey = tableKey;
            item.RowKey = rowKey;
            item.RowDisplay = rowDisplay;
            item.Column = cell.ColumnStart;
            item.Raw = raw;
            item.Source = SourceRef.OfCell(cell);
            item.Signature = zone.FileName + "|" + tableKey + "|" + rowKey + "|" +
                             cell.ColumnStart.ToString(CultureInfo.InvariantCulture);
            zone.Orphans.Add(item);
        }

        /// <summary>
        /// A row that resolves to no template row still carries its numbers: any value that covers no graph of the
        /// blank is recorded as an isolated value, never dropped silently.
        /// </summary>
        private static void AddUnmatchedOrphans(TableModel canon, RowShape shape, List<ColumnModel> cols, ZoneReading zone)
        {
            for (int i = 0; i < shape.DataCells.Count; i++)
            {
                GridCell cell = shape.DataCells[i];
                if (CoversNamedColumn(cell, cols)) continue;
                string raw = TextNorm.Clean(cell.Text);
                if (!IsValueText(raw)) continue;
                AddIsolatedRaw(canon.TableKey, shape.Key, shape.DisplayPath, cell, raw, zone);
            }
        }

        private static CellReading ReadValue(TableModel canon, RowModel canonRow, CellModel canonCell, GridCell reportCell)
        {
            CellReading reading = MakeReading(canon, canonRow, canonCell, reportCell, ValueState.Empty);

            string raw = TextNorm.Clean(reportCell.Text);
            reading.Raw = raw;

            if (raw.Length == 0)
            {
                reading.State = ValueState.Empty;
                return reading;
            }

            long value;
            bool isPair;
            if (TextNorm.TryParseReportValue(raw, out value, out isPair))
            {
                reading.Number = value;
                reading.State = value == 0 ? ValueState.Zero : ValueState.Number;
                if (isPair) reading.Note = "запись A/B: в свод взято B (исходная запись сохранена в Raw)";
                return reading;
            }

            // Text without any digit is a mark, not a mistyped number: skipped, never zero, never blocking.
            if (!IsValueText(raw))
            {
                reading.State = ValueState.SkippedText;
                reading.Note = "в числовой ячейке нет цифр: пропущено; не ноль и не дробь, в сумму не входит";
                return reading;
            }

            // Anything with a digit that is not a valid whole number or A/B pair is unknown and blocks.
            reading.State = ValueState.InvalidText;
            reading.Note = "ожидалось целое неотрицательное число или запись A/B; значение изолировано и не суммируется";
            return reading;
        }

        private static CellReading MakeReading(TableModel canon, RowModel canonRow, CellModel canonCell,
                                               GridCell reportCell, ValueState state)
        {
            CellReading reading = new CellReading();
            reading.TableKey = canon.TableKey;
            reading.RowKey = canonRow.Key;
            reading.RowDisplay = canonRow.DisplayPath;
            reading.ColumnKey = canonCell.ColumnKey;
            reading.ColumnDisplay = canonCell.ColumnDisplay;
            reading.FieldKey = canonCell.FieldKey;
            reading.State = state;
            reading.GridStart = reportCell == null ? canonCell.GridStart : reportCell.ColumnStart;
            reading.GridSpan = reportCell == null ? canonCell.GridSpan : reportCell.ColumnSpan;
            reading.Source = reportCell == null ? null : SourceRef.OfCell(reportCell);
            return reading;
        }

        private static void AddMissingCell(ZoneReading zone, TableModel canon, RowModel canonRow, CellModel canonCell,
                                           ValueState state, string note, SourceRef source)
        {
            CellReading reading = MakeReading(canon, canonRow, canonCell, null, state);
            reading.Note = note;
            reading.Source = source;
            zone.Cells.Add(reading);
        }

        private static void AddMissingRow(ZoneReading zone, TableModel canon, RowModel canonRow, ValueState state, string note,
                                          SourceRef source)
        {
            for (int i = 0; i < canonRow.Cells.Count; i++)
            {
                AddMissingCell(zone, canon, canonRow, canonRow.Cells[i], state, note, source == null ? null : source.Copy());
            }
        }

        private static void AddMissingTable(ZoneReading zone, TableModel canon, string note)
        {
            for (int r = 0; r < canon.Rows.Count; r++)
            {
                AddMissingRow(zone, canon, canon.Rows[r], ValueState.MissingRow, note, null);
            }
        }
    }
}
