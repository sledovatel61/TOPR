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
        /// <summary>Cell exists but holds nothing.</summary>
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
        Unmapped = 9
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
                default: return "вне шаблона";
            }
        }
    }

    public sealed class ThemeRowReading
    {
        public string Title = string.Empty;
        public readonly List<string> FlagKeys = new List<string>();
        public readonly List<string> FlagValues = new List<string>();
    }

    /// <summary>Everything read from one report file, with per-position states and quarantine lists.</summary>
    public sealed class ZoneReading
    {
        public string FilePath = string.Empty;
        public string FileName = string.Empty;
        public string Sha256 = string.Empty;
        public FormatProbeResult Format;
        public bool Readable;
        public int TablesMatched;
        public int TablesExpected;
        public string StructureHash = string.Empty;

        public readonly List<CellReading> Cells = new List<CellReading>();
        public readonly IssueList Issues = new IssueList();
        public readonly Dictionary<string, string> UnmatchedRows = new Dictionary<string, string>();
        public readonly List<string> ExtraColumns = new List<string>();
        public readonly List<string> MissingColumns = new List<string>();
        public readonly List<ThemeRowReading> Themes = new List<ThemeRowReading>();
        public readonly List<string> Notes = new List<string>();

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
                    "). Её содержимое не читается и не суммируется.", zone.FileName);
            }

            zone.StructureHash = Hashing.Sha256Text(structHash.ToString());
            return zone;
        }

        private static void ReadThemes(List<GridTable> grids, bool[] used, TemplateModel template, ZoneReading zone)
        {
            TableModel canon = template.ThemesTable;
            if (canon == null) return;

            for (int g = 0; g < grids.Count; g++)
            {
                if (used[g]) continue;
                int hr = GridShape.DetectHeaderRows(grids[g]);
                int ds = GridShape.DetectDataStart(grids[g], hr);
                List<ColumnModel> cols = GridShape.Columns(grids[g], hr, ds);
                if (cols.Count != canon.Columns.Count) continue;

                bool all = true;
                for (int c = 0; c < cols.Count; c++)
                {
                    if (canon.FindColumn(cols[c].Key) == null) { all = false; break; }
                }
                if (!all) continue;

                used[g] = true;
                grids[g].PropagateVerticalMerges();
                List<RowShape> rows = GridShape.Rows(grids[g], hr, ds, true);
                for (int r = 0; r < rows.Count; r++)
                {
                    RowShape shape = rows[r];
                    ThemeRowReading theme = new ThemeRowReading();
                    theme.Title = shape.PathDisplays.Count > 0 ? shape.PathDisplays[0] : string.Empty;

                    for (int c = 0; c < cols.Count; c++)
                    {
                        GridCell cell = shape.GridRow.CellAt(cols[c].GridStart);
                        string value = cell == null ? string.Empty : TextNorm.Clean(cell.Text);
                        theme.FlagKeys.Add(cols[c].Key);
                        theme.FlagValues.Add(value);
                    }

                    bool any = theme.Title.Length > 0;
                    for (int f = 0; f < theme.FlagValues.Count; f++) any = any || theme.FlagValues[f].Length > 0;
                    if (any) zone.Themes.Add(theme);
                }

                zone.Notes.Add("Раздел 3.2 (темы, знак «+») прочитан как список (" + zone.Themes.Count +
                               " стр.) и НЕ сводится автоматически.");
                return;
            }

            zone.Issues.Add(Severity.Warning, "themes-missing",
                "таблица 3.2 (темы, знак «+») не найдена — она и не должна сводиться, но проверьте бланк", zone.FileName);
        }

        private static bool Score(GridTable grid, TableModel canon, out int score)
        {
            score = int.MinValue;
            if (canon.Columns.Count == 0) return false;

            List<ColumnModel> cols;
            int hrIgnored;
            int dsIgnored;
            bool exact;
            ResolveColumns(grid, canon, out cols, out hrIgnored, out dsIgnored, out exact);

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
                                           out int headerRows, out int dataStart, out bool exact)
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
            }
            else
            {
                columns = own;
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

        private static void ReadTable(GridTable grid, TableModel canon, TemplateModel template, ZoneReading zone,
                                      IDictionary<string, string> rowBindings, StringBuilder structHash)
        {
            List<ColumnModel> cols;
            int hr;
            int ds;
            bool exact;
            ResolveColumns(grid, canon, out cols, out hr, out ds, out exact);

            if (!exact)
            {
                zone.Issues.Add(Severity.Warning, "columns-differ",
                    canon.TableKey + ": набор колонок отличается от утверждённого шаблона " +
                    "(совпало " + CountHits(cols, canon) + " из " + canon.Columns.Count + "). " +
                    "Совпавшие колонки читаются, остальные изолируются.", zone.FileName);
            }

            grid.PropagateVerticalMerges();

            // canonical column key -> report grid column (unambiguous only)
            Dictionary<string, int> columnMap = new Dictionary<string, int>();
            for (int c = 0; c < cols.Count; c++)
            {
                string key = cols[c].Key;
                if (key.Length == 0) continue;
                if (canon.FindColumn(key) == null)
                {
                    if (!zone.ExtraColumns.Contains(key)) zone.ExtraColumns.Add(key);
                    continue;
                }
                if (columnMap.ContainsKey(key))
                {
                    zone.Issues.Add(Severity.Error, "column-ambiguous",
                        canon.TableKey + ": колонка «" + cols[c].Display + "» встречается в отчёте дважды — " +
                        "перестановка неоднозначна", zone.FileName);
                    continue;
                }
                columnMap[key] = cols[c].GridStart;
            }

            for (int c = 0; c < canon.Columns.Count; c++)
            {
                ColumnModel cc = canon.Columns[c];
                if (!columnMap.ContainsKey(cc.Key))
                {
                    if (!zone.MissingColumns.Contains(cc.Key)) zone.MissingColumns.Add(cc.Key);
                }
            }

            List<RowShape> shapes = GridShape.Rows(grid, hr, ds, false);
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
                    if (shape.HasLabel && !zone.UnmatchedRows.ContainsKey(shape.Key))
                    {
                        zone.UnmatchedRows[shape.Key] = shape.DisplayPath;
                        AddTrailingNumberDiagnostic(canon, shape, zone);
                    }
                    continue;
                }

                if (matched.ContainsKey(canonRow.Key))
                {
                    // Two report rows resolve to one template row (labels that differ only by spaces or
                    // punctuation, or a repeated label). Neither may be dropped silently: block the zone.
                    zone.Issues.Add(Severity.Error, "row-collision",
                        canon.TableKey + ": две строки отчёта совпадают с одной строкой шаблона «" +
                        shape.DisplayPath + "» — нельзя однозначно сопоставить", zone.FileName);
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
                AddMissingRow(zone, canon, canonRow, ValueState.MissingRow, note);
            }

            structHash.Append(canon.TableKey).Append(':');
            for (int c = 0; c < cols.Count; c++) structHash.Append(cols[c].Key).Append('|');
            structHash.Append('#');
            for (int i = 0; i < shapes.Count; i++) structHash.Append(shapes[i].Key).Append('|');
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
                zone.FileName);
        }

        private static void ReadRowCells(TableModel canon, RowModel canonRow, RowShape shape,
                                         Dictionary<string, int> columnMap, List<ColumnModel> cols, ZoneReading zone)
        {
            // Report cells grouped by the set of canonical column keys they cover.
            Dictionary<string, GridCell> byKeySet = new Dictionary<string, GridCell>();
            List<string> reportKeys = new List<string>();

            for (int i = 0; i < shape.DataCells.Count; i++)
            {
                GridCell cell = shape.DataCells[i];
                List<string> keys = new List<string>();
                for (int c = 0; c < cols.Count; c++)
                {
                    if (cols[c].GridStart < cell.ColumnStart || cols[c].GridStart > cell.ColumnEnd) continue;
                    string key = cols[c].Key;
                    if (key.Length == 0) continue;
                    int mapped;
                    if (columnMap.TryGetValue(key, out mapped) && mapped == cols[c].GridStart) keys.Add(key);
                }

                string setKey = string.Join(" + ", keys.ToArray());
                if (setKey.Length == 0) continue;
                if (!byKeySet.ContainsKey(setKey)) byKeySet[setKey] = cell;
                reportKeys.Add(setKey);
            }

            List<bool> usedCanonical = new List<bool>();

            for (int i = 0; i < canonRow.Cells.Count; i++)
            {
                CellModel canonCell = canonRow.Cells[i];
                usedCanonical.Add(false);
                string setKey = canonCell.ColumnKey;

                List<string> missingCols = new List<string>();
                for (int c = 0; c < canonCell.Columns.Count; c++)
                {
                    if (!columnMap.ContainsKey(canonCell.Columns[c].Key)) missingCols.Add(canonCell.Columns[c].Key);
                }

                if (missingCols.Count == canonCell.Columns.Count)
                {
                    AddMissingCell(zone, canon, canonRow, canonCell, ValueState.MissingColumn, "колонки нет в отчёте");
                    continue;
                }

                GridCell reportCell;
                if (byKeySet.TryGetValue(setKey, out reportCell))
                {
                    usedCanonical[i] = true;
                    if (canonCell.StructuralNa)
                    {
                        CellReading na = MakeReading(canon, canonRow, canonCell, reportCell, ValueState.StructuralNa);
                        na.Note = canonCell.NaReason;
                        na.Raw = reportCell.Text;
                        zone.Cells.Add(na);
                    }
                    else
                    {
                        zone.Cells.Add(ReadValue(canon, canonRow, canonCell, reportCell));
                    }
                    continue;
                }

                if (canonCell.StructuralNa)
                {
                    AddMissingCell(zone, canon, canonRow, canonCell, ValueState.MergeMismatch,
                        "в отчёте это объединение разбито на отдельные ячейки");
                    continue;
                }

                bool allColumnsPresent = missingCols.Count == 0;
                AddMissingCell(zone, canon, canonRow, canonCell,
                    allColumnsPresent ? ValueState.MergeMismatch : ValueState.MissingCell,
                    allColumnsPresent ? "объединение в отчёте не совпадает с шаблоном" : "ячейки нет в отчёте");
            }

            for (int i = 0; i < reportKeys.Count; i++)
            {
                bool mapped = false;
                for (int r = 0; r < canonRow.Cells.Count; r++)
                {
                    if (string.Equals(canonRow.Cells[r].ColumnKey, reportKeys[i], StringComparison.Ordinal)) { mapped = true; break; }
                }
                if (mapped) continue;

                GridCell orphan;
                if (!byKeySet.TryGetValue(reportKeys[i], out orphan)) continue;
                CellReading reading = new CellReading();
                reading.TableKey = canon.TableKey;
                reading.RowKey = canonRow.Key;
                reading.RowDisplay = canonRow.DisplayPath;
                reading.ColumnKey = reportKeys[i];
                reading.ColumnDisplay = reportKeys[i];
                reading.FieldKey = canon.TableKey + "|" + canonRow.Key + "|" + reportKeys[i];
                reading.Raw = TextNorm.Clean(orphan.Text);
                reading.State = ValueState.Unmapped;
                reading.Note = "в отчёте есть значение в позиции, которой нет в утверждённом шаблоне";
                if (reading.Raw.Length > 0) zone.Cells.Add(reading);
                byKeySet.Remove(reportKeys[i]);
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
            return reading;
        }

        private static void AddMissingCell(ZoneReading zone, TableModel canon, RowModel canonRow, CellModel canonCell,
                                           ValueState state, string note)
        {
            CellReading reading = MakeReading(canon, canonRow, canonCell, null, state);
            reading.Note = note;
            zone.Cells.Add(reading);
        }

        private static void AddMissingRow(ZoneReading zone, TableModel canon, RowModel canonRow, ValueState state, string note)
        {
            for (int i = 0; i < canonRow.Cells.Count; i++)
            {
                AddMissingCell(zone, canon, canonRow, canonRow.Cells[i], state, note);
            }
        }

        private static void AddMissingTable(ZoneReading zone, TableModel canon, string note)
        {
            for (int r = 0; r < canon.Rows.Count; r++)
            {
                AddMissingRow(zone, canon, canon.Rows[r], ValueState.MissingRow, note);
            }
        }
    }
}
