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
        public XElement Node;
        public readonly List<GridCell> Cells = new List<GridCell>();
        public bool IsBandRow;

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
                row.Node = tr;
                int column = 0;

                foreach (XElement tc in tr.Elements(DocxIO.W + "tc"))
                {
                    GridCell cell = new GridCell();
                    cell.Node = tc;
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
                row.IsBandRow = row.Cells.Count == 1 &&
                                row.Cells[0].ColumnStart == 0 &&
                                row.Cells[0].ColumnSpan >= table.GridColumns;

                table.Rows.Add(row);
                rowIndex++;
            }

            if (table.Rows.Count == 0) { error = "таблица без строк"; return null; }
            return table;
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
        /// Text of a cell: direct paragraphs only, all w:t joined. Nested tables are skipped so
        /// that a stray inner table cannot inject text or numbers into a data cell.
        /// </summary>
        public static string ReadCellText(XElement tc)
        {
            StringBuilder sb = new StringBuilder();
            foreach (XElement p in tc.Elements(DocxIO.W + "p"))
            {
                foreach (XElement t in p.Descendants(DocxIO.W + "t"))
                {
                    if (t.Value.Length > 0)
                    {
                        if (sb.Length > 0) sb.Append(' ');
                        sb.Append(t.Value);
                    }
                }
                string tabbed = null;
                foreach (XElement tab in p.Descendants(DocxIO.W + "tab"))
                {
                    if (tabbed == null) tabbed = string.Empty;
                }
                if (p.Element(DocxIO.W + "pPr") != null) { /* paragraph mark only, no text */ }
            }
            return sb.ToString().Trim();
        }
    }
}
