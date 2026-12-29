using System;
using System.Collections.Generic;
using System.Text;
using System.Xml.Linq;

namespace Topr.Core
{
    /// <summary>
    /// Builds the canonical model of the approved template.
    ///
    /// Binding to the researched document:
    ///  * exactly six w:tbl elements that are direct children of w:body;
    ///  * table #1 is the title/attachment header (service, never touched);
    ///  * tables #2..#5 are the four numeric tables;
    ///  * table #6 is section 3.2 (themes with '+'), carried into the summary as a list by category.
    ///
    /// Formatting (fonts, widths, colours, row heights, shadings) is deliberately ignored:
    /// identity comes from the visible labels plus the grid structure (gridSpan/vMerge).
    /// </summary>
    public static class TemplateExtractor
    {
        public const int ExpectedBodyTables = 6;
        public const int ExpectedNumericTables = 4;

        public static string TableKeyFor(int bodyIndex)
        {
            return "T" + (bodyIndex + 1).ToString();
        }

        public static TemplateModel Extract(string path)
        {
            TemplateModel model = new TemplateModel();
            model.Path = path ?? string.Empty;

            if (string.IsNullOrEmpty(path))
            {
                model.Issues.Add(Severity.Error, "template-path", "не задан путь к утверждённому шаблону", string.Empty);
                return model;
            }

            model.Sha256 = Hashing.Sha256File(path);

            FormatProbeResult probe = FormatProbe.Probe(path);
            if (!probe.IsWordprocessing)
            {
                model.Issues.Add(Severity.Error, "template-format",
                    "шаблон не является DOCX: " + probe.KindText + ". " + probe.Advice, path);
                return model;
            }

            string error;
            XDocument document = DocxIO.LoadDocument(path, out error);
            if (document == null)
            {
                model.Issues.Add(Severity.Error, "template-unreadable", "шаблон не читается: " + error, path);
                return model;
            }

            return Build(document, model);
        }

        /// <summary>
        /// Same canonical model, built from an already loaded document (used by the exporter so
        /// that model nodes belong to the very document instance that will be written).
        /// </summary>
        public static TemplateModel ExtractFromDocument(XDocument document, string path)
        {
            TemplateModel model = new TemplateModel();
            model.Path = path ?? string.Empty;
            model.Sha256 = Hashing.Sha256File(model.Path);
            return Build(document, model);
        }

        private static TemplateModel Build(XDocument document, TemplateModel model)
        {
            string error;
            List<GridTable> bodyTables = GridTable.ReadBodyTables(document, out error);
            if (bodyTables == null || bodyTables.Count == 0)
            {
                model.Issues.Add(Severity.Error, "template-tables", "таблицы не найдены: " + error, model.Path);
                return model;
            }

            if (bodyTables.Count != ExpectedBodyTables)
            {
                model.Issues.Add(Severity.Error, "template-table-count",
                    "в шаблоне " + bodyTables.Count + " таблиц(ы) в body вместо ожидаемых " + ExpectedBodyTables +
                    ". Это не похоже на утверждённый бланк ТОПР.", model.Path);
            }

            for (int i = 0; i < bodyTables.Count; i++)
            {
                TableRole role;
                if (i == 0) role = TableRole.Service;
                else if (i == ExpectedBodyTables - 1) role = TableRole.Themes;
                else role = TableRole.Numeric;

                model.Tables.Add(BuildTable(bodyTables[i], i, role, model.Issues));
            }

            if (model.NumericTables.Count != ExpectedNumericTables)
            {
                model.Issues.Add(Severity.Error, "template-numeric-count",
                    "числовых таблиц " + model.NumericTables.Count + " вместо " + ExpectedNumericTables, model.Path);
            }

            for (int i = 0; i < model.Tables.Count; i++)
            {
                TableModel t = model.Tables[i];
                if (t.Role == TableRole.Numeric && t.LogicalPositionCount == 0)
                {
                    model.Issues.Add(Severity.Error, "template-empty-table",
                        t.TableKey + ": не найдено ни одной числовой позиции", model.Path);
                }
                if (t.Ambiguous)
                {
                    model.Issues.Add(Severity.Error, "template-ambiguous", t.TableKey + ": " + t.AmbiguityReason, model.Path);
                }
            }

            model.Signature = ComputeTemplateSignature(model);
            return model;
        }

        public static string ComputeTemplateSignature(TemplateModel model)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < model.Tables.Count; i++)
            {
                TableModel t = model.Tables[i];
                sb.Append(t.TableKey).Append(':').Append(t.Role).Append(';');
                for (int c = 0; c < t.Columns.Count; c++) sb.Append(t.Columns[c].Key).Append('|');
                sb.Append('#');
                for (int r = 0; r < t.Rows.Count; r++) sb.Append(t.Rows[r].Key).Append('|');
                sb.Append('\n');
            }
            return Hashing.Sha256Text(sb.ToString());
        }

        private static TableModel BuildTable(GridTable grid, int bodyIndex, TableRole role, IssueList issues)
        {
            TableModel table = new TableModel();
            table.BodyIndex = bodyIndex;
            table.TableKey = TableKeyFor(bodyIndex);
            table.Role = role;
            table.GridColumns = grid.GridColumns;

            if (role == TableRole.Service)
            {
                // Title/attachment header: counted as table #1, never edited, never summed.
                return table;
            }

            grid.PropagateVerticalMerges();

            table.HeaderRowCount = role == TableRole.Themes
                ? GridShape.DetectThemesHeaderRows(grid)
                : GridShape.DetectHeaderRows(grid);
            table.DataStart = GridShape.DetectDataStart(grid, table.HeaderRowCount);

            List<ColumnModel> columns = GridShape.Columns(grid, table.HeaderRowCount, table.DataStart);
            for (int i = 0; i < columns.Count; i++)
            {
                ColumnModel col = columns[i];
                string key = col.Key;
                string display = col.Display;

                if (key.Length == 0)
                {
                    key = "?COL" + col.GridStart.ToString();
                    display = "(колонка " + (col.GridStart - table.DataStart + 1) + " без заголовка)";
                    issues.Add(Severity.Warning, "column-no-header",
                        table.TableKey + ": у колонки " + (col.GridStart - table.DataStart + 1) + " нет заголовка",
                        table.TableKey);
                }

                if (table.FindColumn(key) != null)
                {
                    table.Ambiguous = true;
                    table.AmbiguityReason = "одинаковые заголовки колонок: «" + display +
                                            "». Сопоставление и суммы по таким колонкам недопустимы.";
                    issues.Add(Severity.Error, "column-duplicate",
                        table.TableKey + ": повторяющийся заголовок колонки «" + display + "»", table.TableKey);
                }

                col.Key = key;
                col.Display = display;
                table.Columns.Add(col);
                table.HeaderKeys.Add(key);
                table.HeaderDisplays.Add(display);
            }

            if (table.Columns.Count == 0)
            {
                table.Ambiguous = true;
                table.AmbiguityReason = "не найдено ни одной колонки данных";
            }

            bool labelsOptional = role == TableRole.Themes;

            List<RowShape> shapes = GridShape.Rows(grid, table.HeaderRowCount, table.DataStart, labelsOptional);
            Dictionary<string, int> seen = new Dictionary<string, int>();

            for (int i = 0; i < shapes.Count; i++)
            {
                RowShape shape = shapes[i];

                RowModel row = new RowModel();
                row.Key = shape.Key;
                row.Block = shape.Block;
                row.ParentKey = shape.ParentKey;
                row.DisplayPath = shape.DisplayPath;
                row.GridRowIndex = shape.GridRow.Index;
                row.Node = shape.GridRow.Node;

                if (shape.Block.Length > 0 && !table.BlockOrder.Contains(shape.Block)) table.BlockOrder.Add(shape.Block);

                if (!shape.HasLabel && !labelsOptional)
                {
                    table.Ambiguous = true;
                    table.AmbiguityReason = "строка " + (shape.GridRow.Index + 1) + " в блоке «" + shape.Block + "» без подписи";
                    issues.Add(Severity.Error, "row-no-label",
                        table.TableKey + ": строка " + (shape.GridRow.Index + 1) + " без подписи", table.TableKey);
                }

                if (!labelsOptional)
                {
                    int existing;
                    if (seen.TryGetValue(row.Key, out existing))
                    {
                        table.Ambiguous = true;
                        string where = (row.Block.Length > 0 ? row.Block + " > " : string.Empty) + row.DisplayPath;
                        table.AmbiguityReason = "две строки с одинаковым путём «" + where +
                                                "» (включая повторные «Всего»): нельзя однозначно сопоставить.";
                        issues.Add(Severity.Error, "row-duplicate",
                            table.TableKey + ": повторяющийся путь строки «" + where + "»", table.TableKey);
                    }
                    else
                    {
                        seen[row.Key] = shape.GridRow.Index;
                    }
                }

                BuildRowCells(grid, table, row, shape.DataCells, issues);
                table.Rows.Add(row);
            }

            StringBuilder sig = new StringBuilder();
            for (int i = 0; i < table.Columns.Count; i++) sig.Append(table.Columns[i].Key).Append('|');
            sig.Append('#');
            for (int i = 0; i < table.Rows.Count; i++) sig.Append(table.Rows[i].Key).Append('|');
            table.Signature = Hashing.Sha256Text(sig.ToString());

            return table;
        }

        private static void BuildRowCells(GridTable grid, TableModel table, RowModel row, List<GridCell> dataCells, IssueList issues)
        {
            for (int i = 0; i < dataCells.Count; i++)
            {
                GridCell cell = dataCells[i];

                CellModel model = new CellModel();
                model.TableKey = table.TableKey;
                model.Row = row;
                model.GridStart = cell.ColumnStart;
                model.GridSpan = cell.ColumnSpan;
                model.Node = cell.Node;

                for (int c = 0; c < table.Columns.Count; c++)
                {
                    ColumnModel col = table.Columns[c];
                    if (col.GridStart >= cell.ColumnStart && col.GridStart <= cell.ColumnEnd) model.Columns.Add(col);
                }

                if (model.Columns.Count == 0)
                {
                    issues.Add(Severity.Warning, "cell-outside-columns",
                        table.TableKey + ": есть область данных вне колонок (позиция " + (cell.ColumnStart + 1) + ")",
                        row.DisplayPath);
                    continue;
                }

                if (model.Columns.Count > 1)
                {
                    model.StructuralNa = true;
                    model.NaReason = "объединено по горизонтали: «" + model.ColumnDisplay + "» (значение не разделяется)";
                }
                else if (cell.Merge == VMergeKind.Continue)
                {
                    model.StructuralNa = true;
                    model.NaReason = "вертикальное объединение: продолжение ячейки сверху (значение не разделяется)";
                }
                else if (cell.Merge == VMergeKind.Restart && grid.HasVerticalContinuation(row.GridRowIndex, cell.ColumnStart))
                {
                    model.StructuralNa = true;
                    model.NaReason = "вертикальное объединение: одна ячейка на несколько строк (значение не разделяется)";
                }

                row.Cells.Add(model);
            }
        }
    }
}
