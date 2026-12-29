using System;
using System.Collections.Generic;
using System.Text;
using System.Xml.Linq;

namespace Topr.Core
{
    public enum VMergeKind
    {
        None = 0,
        Restart = 1,
        Continue = 2
    }

    /// <summary>One physical w:tc with its position in the table grid.</summary>
    public sealed class GridCell
    {
        public int ColumnStart;
        public int ColumnSpan = 1;
        public VMergeKind Merge = VMergeKind.None;
        public string Text = string.Empty;
        public XElement Node;
        /// <summary>The physical row this cell belongs to, and its 0-based position among the row's w:tc elements.</summary>
        public GridRow Row;
        public int CellIndex;
        public bool HasNestedTable;
        public int ParagraphCount;

        public int ColumnEnd { get { return ColumnStart + ColumnSpan - 1; } }

        public bool Covers(int column)
        {
            return column >= ColumnStart && column <= ColumnEnd;
        }
    }

    public sealed class GridRow
    {
        public int Index;
        /// <summary>Body table this row belongs to (0-based, as GridTable.BodyIndex).</summary>
        public int TableIndex;
        public XElement Node;
        public readonly List<GridCell> Cells = new List<GridCell>();
        public bool IsBandRow;

        /// <summary>
        /// A section band spans the whole grid from its first position. Cells after it that lie beyond the grid
        /// (trailing cells of the same physical row) do not make it a label row: they are read separately as
        /// trailers of the band, never assigned to a graph.
        /// </summary>
        internal static bool IsSectionBand(GridRow row, int namedWidth)
        {
            if (row.Cells.Count == 0) return false;
            GridCell first = row.Cells[0];
            if (first.ColumnStart != 0 || first.ColumnEnd + 1 < namedWidth) return false;
            for (int c = 1; c < row.Cells.Count; c++)
            {
                if (row.Cells[c].ColumnStart < namedWidth) return false;
            }
            return true;
        }

        public GridCell CellAt(int column)
        {
            for (int i = 0; i < Cells.Count; i++)
            {
                if (Cells[i].Covers(column)) return Cells[i];
            }
            return null;
        }
    }

    /// <summary>
    /// A table flattened into a logical grid. Nested tables inside cells are NOT part of the
    /// grid (their text is deliberately excluded) - that is what makes the extra empty table
    /// inside the main TOPR table harmless.
    /// </summary>
    public sealed class GridTable
    {
        public int BodyIndex;
        public int GridColumns;
        public int NamedWidth;
        public XElement Node;
        public readonly List<GridRow> Rows = new List<GridRow>();

        public static GridTable Read(XElement tbl, int bodyIndex, out string error)
        {
            error = null;
            GridTable table = new GridTable();
            table.Node = tbl;
            table.BodyIndex = bodyIndex;

            XElement grid = tbl.Element(DocxIO.W + "tblGrid");
            if (grid != null)
            {
                foreach (XElement col in grid.Elements(DocxIO.W + "gridCol")) table.GridColumns++;
            }

            int rowIndex = 0;
            foreach (XElement tr in tbl.Elements(DocxIO.W + "tr"))
            {
                if (rowIndex >= Limits.MaxTableRows)
                {
                    error = "таблица содержит больше " + Limits.MaxTableRows + " строк";
                    return null;
                }

                GridRow row = new GridRow();
                row.Index = rowIndex;
                row.TableIndex = bodyIndex;
                row.Node = tr;
                int column = 0;
                int cellNumber = 0;

                foreach (XElement tc in tr.Elements(DocxIO.W + "tc"))
                {
                    GridCell cell = new GridCell();
                    cell.Node = tc;
                    cell.Row = row;
                    cell.CellIndex = cellNumber;
                    cellNumber++;
                    cell.ColumnStart = column;
                    cell.ColumnSpan = 1;

                    XElement tcPr = tc.Element(DocxIO.W + "tcPr");
                    if (tcPr != null)
                    {
                        XElement span = tcPr.Element(DocxIO.W + "gridSpan");
                        if (span != null)
                        {
                            XAttribute v = span.Attribute(DocxIO.W + "val");
                            int parsed;
                            if (v != null && int.TryParse(v.Value, out parsed) && parsed > 0 && parsed <= Limits.MaxTableColumns)
                            {
                                cell.ColumnSpan = parsed;
                            }
                        }

                        XElement vm = tcPr.Element(DocxIO.W + "vMerge");
                        if (vm != null)
                        {
                            XAttribute v = vm.Attribute(DocxIO.W + "val");
                            cell.Merge = (v != null && v.Value == "restart") ? VMergeKind.Restart : VMergeKind.Continue;
                        }
                    }

                    cell.ParagraphCount = CountDirect(tc, "p");
                    cell.HasNestedTable = tc.Element(DocxIO.W + "tbl") != null;
                    cell.Text = ReadCellText(tc);

                    row.Cells.Add(cell);
                    column += cell.ColumnSpan;
                }

                if (table.GridColumns == 0) table.GridColumns = Math.Max(column, 1);

                table.Rows.Add(row);
                rowIndex++;
            }

            if (table.Rows.Count == 0) { error = "таблица без строк"; return null; }

            // Section bands are judged against the named width, not the tblGrid: a wider grid (for example one extra
            // trailing position) must not turn every section band into an unrecognised label row.
            table.NamedWidth = ComputeNamedWidth(table);
            for (int r = 0; r < table.Rows.Count; r++)
            {
                table.Rows[r].IsBandRow = GridRow.IsSectionBand(table.Rows[r], table.NamedWidth);
            }
            return table;
        }

        /// <summary>
        /// Width of the named graphs: the grid position after the last cell with text in the header rows (the same rows
        /// that GridShape treats as headings). Falls back to the tblGrid width when no heading is found.
        /// </summary>
        private static int ComputeNamedWidth(GridTable table)
        {
            int width = 0;
            int max = Math.Min(2, table.Rows.Count);
            for (int i = 0; i < max; i++)
            {
                GridRow row = table.Rows[i];
                int right = 0;
                int textual = 0;
                for (int c = 0; c < row.Cells.Count; c++)
                {
                    if (row.Cells[c].ColumnStart == 0) continue;
                    right++;
                    string key = TextNorm.Clean(row.Cells[c].Text);
                    if (key.Length > 0 && !TextNorm.IsDigits(key)) textual++;
                }
                if (right < 3) break;
                if (textual < Math.Max(2, (right + 1) / 2)) break;

                for (int c = 0; c < row.Cells.Count; c++)
                {
                    if (TextNorm.Clean(row.Cells[c].Text).Length == 0) continue;
                    if (row.Cells[c].ColumnEnd + 1 > width) width = row.Cells[c].ColumnEnd + 1;
                }
            }
            return width > 0 ? width : table.GridColumns;
        }

        /// <summary>
        /// Propagates the text of a vertically merged cell (vMerge restart) into its
        /// continuation cells, so that group labels are visible on every row they span.
        /// </summary>
        public void PropagateVerticalMerges()
        {
            Dictionary<int, string> memory = new Dictionary<int, string>();
            for (int r = 0; r < Rows.Count; r++)
            {
                GridRow row = Rows[r];
                for (int c = 0; c < row.Cells.Count; c++)
                {
                    GridCell cell = row.Cells[c];
                    if (cell.Merge == VMergeKind.Continue)
                    {
                        string inherited;
                        cell.Text = memory.TryGetValue(cell.ColumnStart, out inherited) ? inherited : string.Empty;
                    }
                    else if (cell.Merge == VMergeKind.Restart)
                    {
                        memory[cell.ColumnStart] = cell.Text;
                    }
                }
            }
        }

        /// <summary>True when the given row has a continuation cell in the same column below it.</summary>
        public bool HasVerticalContinuation(int rowIndexFrom, int columnStart)
        {
            for (int r = rowIndexFrom + 1; r < Rows.Count; r++)
            {
                GridCell cell = Rows[r].CellAt(columnStart);
                if (cell == null) return false;
                if (cell.ColumnStart != columnStart) return false;
                if (cell.Merge == VMergeKind.Continue) return true;
                return false;
            }
            return false;
        }

        public static List<GridTable> ReadBodyTables(XDocument document, out string error)
        {
            error = null;
            List<GridTable> result = new List<GridTable>();
            if (document == null || document.Root == null) { error = "документ пуст"; return result; }

            XElement body = document.Root.Element(DocxIO.W + "body");
            if (body == null) { error = "в документе нет w:body"; return result; }

            int index = 0;
            foreach (XElement child in body.Elements())
            {
                if (child.Name != DocxIO.W + "tbl") continue;
                string tableError;
                GridTable table = Read(child, index, out tableError);
                if (table == null)
                {
                    error = "таблица #" + (index + 1) + ": " + tableError;
                    return result;
                }
                result.Add(table);
                index++;
            }
            return result;
        }

        private static int CountDirect(XElement parent, string localName)
        {
            int n = 0;
            foreach (XElement child in parent.Elements(DocxIO.W + localName)) n++;
            return n;
        }

        /// <summary>
        /// Text of a cell: direct paragraphs only. Runs are concatenated exactly as Word stores them:
        /// a split inside a number («7» and «2» in neighbouring runs) gives «72», never «7 2».
        /// Real separators are kept as they are in the document: tab (w:tab in a run) becomes a tab,
        /// line break (w:br / w:cr) and paragraph boundary become a newline, a non-breaking hyphen becomes «-».
        /// Nothing is added between runs. Nested tables are skipped so that a stray inner table cannot
        /// inject text or numbers into a data cell.
        /// </summary>
        public static string ReadCellText(XElement tc)
        {
            StringBuilder sb = new StringBuilder();
            bool firstParagraph = true;
            foreach (XElement p in tc.Elements(DocxIO.W + "p"))
            {
                if (!firstParagraph) sb.Append('\n');
                firstParagraph = false;

                foreach (XElement node in p.Descendants())
                {
                    if (node.Name == DocxIO.W + "t")
                    {
                        sb.Append(node.Value);
                    }
                    else if (IsRunContent(node, "tab"))
                    {
                        sb.Append('\t');
                    }
                    else if (IsRunContent(node, "br") || IsRunContent(node, "cr"))
                    {
                        sb.Append('\n');
                    }
                    else if (IsRunContent(node, "noBreakHyphen"))
                    {
                        sb.Append('-');
                    }
                }
            }
            return sb.ToString().Trim();
        }

        /// <summary>True for a run content element (w:tab, w:br...) directly inside a run. Tab stops in w:pPr are not text.</summary>
        private static bool IsRunContent(XElement node, string localName)
        {
            return node.Name == DocxIO.W + localName && node.Parent != null && node.Parent.Name == DocxIO.W + "r";
        }
    }
}
