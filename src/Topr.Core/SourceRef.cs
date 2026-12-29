using System;
using System.Globalization;
using System.Text;

namespace Topr.Core
{
    /// <summary>
    /// Where something sits in a report file, numbered the way Word counts it inside that file: the body table
    /// (1-based, top-level tables in document order), the physical row inside it and the physical cell inside the row.
    /// These are NOT the canonical T# of the blank. Zero means «not known» (a table only, or nothing at all).
    /// Nothing here is guessed: a number is set only from the reader's own physical position.
    /// </summary>
    public sealed class SourceRef
    {
        public int Table;
        public int Row;
        public int Cell;

        /// <summary>The label of the physical row as written in the report (first non-empty cell); empty if none.</summary>
        public string RowLabel = string.Empty;

        /// <summary>The cell text as the reader sees it (cleaned, not corrected).</summary>
        public string Raw = string.Empty;

        /// <summary>One line on what is wrong or missing here, when this reference stands for a structural item.</summary>
        public string Text = string.Empty;

        public static SourceRef OfTable(int bodyIndex)
        {
            SourceRef s = new SourceRef();
            s.Table = bodyIndex + 1;
            return s;
        }

        public static SourceRef OfRow(GridRow row)
        {
            if (row == null) return null;
            SourceRef s = new SourceRef();
            s.Table = row.TableIndex + 1;
            s.Row = row.Index + 1;
            s.RowLabel = LabelOf(row);
            return s;
        }

        public static SourceRef OfCell(GridCell cell)
        {
            if (cell == null) return null;
            SourceRef s = cell.Row == null ? new SourceRef() : OfRow(cell.Row);
            s.Cell = cell.CellIndex + 1;
            s.Raw = TextNorm.Clean(cell.Text);
            return s;
        }

        public SourceRef WithText(string text)
        {
            Text = text ?? string.Empty;
            return this;
        }

        public SourceRef Copy()
        {
            SourceRef s = new SourceRef();
            s.Table = Table;
            s.Row = Row;
            s.Cell = Cell;
            s.RowLabel = RowLabel;
            s.Raw = Raw;
            s.Text = Text;
            return s;
        }

        /// <summary>The text to search for with Ctrl+F: the row label when the row has one, otherwise the cell text.</summary>
        public string FindText()
        {
            return RowLabel.Length > 0 ? RowLabel : Raw;
        }

        /// <summary>Human text: table, row, cell and raw text, with the file's own numbers.</summary>
        public string Describe()
        {
            if (Table <= 0) return "файл целиком: координата внутри файла не определена";
            StringBuilder sb = new StringBuilder();
            sb.Append("таблица ").Append(Table.ToString(CultureInfo.InvariantCulture));
            if (Row > 0)
            {
                sb.Append(", строка ").Append(Row.ToString(CultureInfo.InvariantCulture));
                if (RowLabel.Length > 0) sb.Append(" («").Append(RowLabel).Append("»)");
            }
            if (Cell > 0) sb.Append(", ячейка ").Append(Cell.ToString(CultureInfo.InvariantCulture));
            if (Raw.Length > 0) sb.Append(", текст «").Append(Raw).Append("»");
            sb.Append(" (номера по порядку в файле Word)");
            return sb.ToString();
        }

        private static string LabelOf(GridRow row)
        {
            for (int i = 0; i < row.Cells.Count; i++)
            {
                string text = TextNorm.Clean(row.Cells[i].Text);
                if (text.Length > 0) return text;
            }
            return string.Empty;
        }
    }
}
