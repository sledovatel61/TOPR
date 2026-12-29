using System;
using System.Collections.Generic;
using System.Text;

namespace Topr.Core
{
    /// <summary>One row of a table reduced to what identities are made of.</summary>
    public sealed class RowShape
    {
        public GridRow GridRow;
        public string Key = string.Empty;
        public string DisplayPath = string.Empty;
        public string Block = string.Empty;
        public string ParentKey = string.Empty;
        public bool HasLabel;
        public readonly List<GridCell> DataCells = new List<GridCell>();
        public readonly List<string> PathKeys = new List<string>();
        public readonly List<string> PathDisplays = new List<string>();
    }

    /// <summary>
    /// Single implementation of the grid -> identity reduction. The template extractor and the
    /// report reader MUST use this same code, otherwise keys would drift between them and the
    /// whole matching would be unreliable.
    /// </summary>
    public static class GridShape
    {
        public static int DetectHeaderRows(GridTable grid)
        {
            int count = 0;
            int max = Math.Min(2, grid.Rows.Count);
            for (int i = 0; i < max; i++)
            {
                GridRow row = grid.Rows[i];
                if (row.IsBandRow) break;

                List<GridCell> right = new List<GridCell>();
                for (int c = 0; c < row.Cells.Count; c++)
                {
                    if (row.Cells[c].ColumnStart > 0) right.Add(row.Cells[c]);
                }
                if (right.Count < 3) break;

                int textual = 0;
                for (int c = 0; c < right.Count; c++)
                {
                    string key = TextNorm.Clean(right[c].Text);
                    if (key.Length > 0 && !TextNorm.IsDigits(key)) textual++;
                }
                int required = Math.Max(2, (right.Count + 1) / 2);
                if (textual < required) break;
                count++;
            }
            return count;
        }

        public static int DetectDataStart(GridTable grid, int headerRows)
        {
            if (headerRows > 0 && grid.Rows.Count > 0 && grid.Rows[0].Cells.Count >= 2)
            {
                return grid.Rows[0].Cells[1].ColumnStart;
            }
            return 0;
        }

        /// <summary>
        /// Column identities from the header rows. A cell spanning several grid columns shares
        /// its label; the deeper header row is what usually disambiguates it.
        /// </summary>
        public static List<ColumnModel> Columns(GridTable grid, int headerRows, int dataStart)
        {
            List<ColumnModel> columns = new List<ColumnModel>();
            if (headerRows <= 0) return columns;

            for (int column = dataStart; column < grid.GridColumns; column++)
            {
                List<string> parts = new List<string>();
                List<string> display = new List<string>();

                for (int h = 0; h < headerRows && h < grid.Rows.Count; h++)
                {
                    GridCell cell = grid.Rows[h].CellAt(column);
                    if (cell == null) continue;
                    string key = TextNorm.Key(cell.Text);
                    if (key.Length == 0) continue;
                    if (parts.Count > 0 && parts[parts.Count - 1] == key) continue; // echoes of vMerge
                    parts.Add(key);
                    display.Add(TextNorm.Clean(cell.Text));
                }

                ColumnModel model = new ColumnModel();
                model.Key = TextNorm.Join(" / ", parts);
                model.Display = TextNorm.Join(" > ", display);
                model.GridStart = column;
                columns.Add(model);
            }
            return columns;
        }

        /// <summary>
        /// Row identities: block (full-width band row) + the FULL chain of visible labels.
        /// Every prefix of the chain is itself an identity, so a nested label never borrows a
        /// parent from an unrelated neighbouring row - the chain is derived from the row itself.
        /// Two rows with the same visible path really are indistinguishable and must be flagged.
        /// </summary>
        public static List<RowShape> Rows(GridTable grid, int headerRows, int dataStart, bool labelsOptional)
        {
            List<RowShape> rows = new List<RowShape>();
            string block = string.Empty;

            for (int r = headerRows; r < grid.Rows.Count; r++)
            {
                GridRow gridRow = grid.Rows[r];

                if (gridRow.IsBandRow)
                {
                    block = TextNorm.Key(gridRow.Cells[0].Text);
                    continue;
                }

                RowShape shape = new RowShape();
                shape.GridRow = gridRow;
                shape.Block = block;

                for (int c = 0; c < gridRow.Cells.Count; c++)
                {
                    GridCell cell = gridRow.Cells[c];
                    if (cell.ColumnStart >= dataStart) continue;
                    string key = TextNorm.Key(cell.Text);
                    if (key.Length == 0) continue;
                    shape.PathKeys.Add(key);
                    shape.PathDisplays.Add(TextNorm.Clean(cell.Text));
                }

                for (int c = 0; c < gridRow.Cells.Count; c++)
                {
                    GridCell cell = gridRow.Cells[c];
                    if (cell.ColumnStart >= dataStart) shape.DataCells.Add(cell);
                }

                if (shape.PathKeys.Count == 0 && shape.DataCells.Count == 0) continue;

                shape.DisplayPath = TextNorm.ToDisplayPath(shape.PathDisplays);
                shape.HasLabel = shape.PathKeys.Count > 0;

                if (!shape.HasLabel)
                {
                    shape.Key = labelsOptional
                        ? "R" + (rows.Count + 1).ToString()
                        : block + "|<БЕЗ ПОДПИСИ>#r" + gridRow.Index.ToString();
                    rows.Add(shape);
                    continue;
                }

                string chain = block;
                for (int i = 0; i < shape.PathKeys.Count; i++)
                {
                    chain = chain.Length == 0 ? shape.PathKeys[i] : chain + "|" + shape.PathKeys[i];
                }

                // ParentKey must be the chain WITHOUT the last component.
                StringBuilder parent = new StringBuilder(block);
                for (int i = 0; i < shape.PathKeys.Count - 1; i++)
                {
                    parent.Append(parent.Length > 0 ? "|" : string.Empty);
                    parent.Append(shape.PathKeys[i]);
                }
                shape.ParentKey = parent.ToString();
                shape.Key = chain;

                rows.Add(shape);
            }
            return rows;
        }
    }
}
