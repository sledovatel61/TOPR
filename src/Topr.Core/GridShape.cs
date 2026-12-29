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

        /// <summary>Labels written in this very row, left to right (vertical-merge echoes included).</summary>
        public readonly List<string> PathKeys = new List<string>();
        public readonly List<string> PathDisplays = new List<string>();

        /// <summary>Full parent context: every label from the block down to this row, in order.</summary>
        public readonly List<string> ChainKeys = new List<string>();
        public readonly List<string> ChainDisplays = new List<string>();
    }

    /// <summary>
    /// Single implementation of the grid -> identity reduction. The template extractor and the
    /// report reader MUST use this same code, otherwise keys would drift between them and the
    /// whole matching would be unreliable.
    /// </summary>
    public static class GridShape
    {
        /// <summary>One label on the context stack: a row's own label or a parent that is still open.</summary>
        private sealed class LabelNode
        {
            public int Start;
            public string Key = string.Empty;
            public string Display = string.Empty;
            public bool Full;
        }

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

        /// <summary>
        /// Header rows of section 3.2. The generic DetectHeaderRows is made for numeric tables: it reads a row of
        /// several «+» as a second heading, and it needs three category columns to see a heading at all. Section 3.2
        /// has its own rule: the header is the row with the title heading («Название темы») and, at most, one row
        /// directly below it that has no title and no «+» but carries text in the category columns.
        /// Requires PropagateVerticalMerges to have run on the grid.
        /// </summary>
        public static int DetectThemesHeaderRows(GridTable grid)
        {
            int titleRow = -1;
            for (int r = 0; r < Math.Min(2, grid.Rows.Count); r++)
            {
                GridRow row = grid.Rows[r];
                if (row.Cells.Count > 0 && TextNorm.Key(row.Cells[0].Text).StartsWith("НАЗВАНИЕТЕМ", StringComparison.Ordinal))
                {
                    titleRow = r;
                    break;
                }
            }
            if (titleRow < 0) return 0;

            int count = titleRow + 1;
            if (count < 2 && count < grid.Rows.Count && IsThemesSubheading(grid.Rows[count])) count++;
            return count;
        }

        private static bool IsThemesSubheading(GridRow row)
        {
            GridCell title = row.CellAt(0);
            bool titleEmpty = title == null || title.Merge == VMergeKind.Continue || TextNorm.Clean(title.Text).Length == 0;
            if (!titleEmpty) return false;

            bool hasText = false;
            for (int c = 0; c < row.Cells.Count; c++)
            {
                if (row.Cells[c].ColumnStart == 0) continue;
                string value = TextNorm.Clean(row.Cells[c].Text);
                if (FlagMark.IsPlus(value)) return false;
                if (value.Length > 0) hasText = true;
            }
            return hasText;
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

            GridCell[] previousPhysical = null;
            ColumnModel previous = null;
            for (int column = dataStart; column < grid.GridColumns; column++)
            {
                List<string> parts = new List<string>();
                List<string> display = new List<string>();
                GridCell[] physical = new GridCell[headerRows];

                for (int h = 0; h < headerRows && h < grid.Rows.Count; h++)
                {
                    GridCell cell = grid.Rows[h].CellAt(column);
                    physical[h] = cell;
                    if (cell == null) continue;
                    string key = TextNorm.Key(cell.Text);
                    if (key.Length == 0) continue;
                    if (parts.Count > 0 && parts[parts.Count - 1] == key) continue; // echoes of vMerge
                    parts.Add(key);
                    display.Add(TextNorm.Clean(cell.Text));
                }

                // One physical heading cell that spans several grid positions is ONE column: the same cell
                // object in every header row. Grid positions are never counted as separate graphs.
                // Only a NAMED physical heading merges. An unnamed span (a label area) keeps its per-position
                // columns, as before, so the blank's own structure does not change.
                if (previous != null && previous.Key.Length > 0 && SamePhysicalHeading(previousPhysical, physical))
                {
                    previous.GridEnd = column;
                    continue;
                }

                ColumnModel model = new ColumnModel();
                model.Key = TextNorm.Join(" / ", parts);
                model.Display = TextNorm.Join(" > ", display);
                model.GridStart = column;
                model.GridEnd = column;
                columns.Add(model);
                previous = model;
                previousPhysical = physical;
            }
            return columns;
        }

        private static bool SamePhysicalHeading(GridCell[] a, GridCell[] b)
        {
            if (a == null || b == null || a.Length != b.Length) return false;
            for (int h = 0; h < a.Length; h++)
            {
                if (a[h] == null || b[h] == null) return false;
                if (!object.ReferenceEquals(a[h], b[h])) return false;
            }
            return true;
        }

        /// <summary>
        /// Row identities: block (full-width band row) + the parent context + the row's own labels.
        ///
        /// The parent context is a stack of open labels, filled from the rows above in the same
        /// block (see PushLabel below). A row therefore carries its ancestors with it:
        /// «ИЗ НИХ / ПРЕСТУПЛЕНИЙ ПРОШЛЫХ ЛЕТ» under «Всего» and the same pair under «Изнасиловано … всего»
        /// are different identities, while both rows keep only their own labels visible in the form.
        /// Two rows with the same full chain really are indistinguishable and must be flagged.
        /// </summary>
        public static List<RowShape> Rows(GridTable grid, int headerRows, int dataStart, bool labelsOptional)
        {
            List<RowShape> rows = new List<RowShape>();
            string block = string.Empty;      // display form of the block (kept for people)
            string blockKey = string.Empty;   // identity form of the block (used in keys)
            List<LabelNode> context = new List<LabelNode>();

            for (int r = headerRows; r < grid.Rows.Count; r++)
            {
                GridRow gridRow = grid.Rows[r];

                if (gridRow.IsBandRow)
                {
                    block = TextNorm.Clean(gridRow.Cells[0].Text).ToUpperInvariant();
                    blockKey = TextNorm.Key(gridRow.Cells[0].Text);
                    context.Clear();
                    continue;
                }

                RowShape shape = new RowShape();
                shape.GridRow = gridRow;
                shape.Block = block;

                for (int c = 0; c < gridRow.Cells.Count; c++)
                {
                    GridCell cell = gridRow.Cells[c];
                    if (cell.ColumnStart >= dataStart) shape.DataCells.Add(cell);
                }

                for (int c = 0; c < gridRow.Cells.Count; c++)
                {
                    GridCell cell = gridRow.Cells[c];
                    if (cell.ColumnStart >= dataStart) continue;
                    string key = TextNorm.Key(cell.Text);
                    if (key.Length == 0) continue;               // empty label cell: transparent
                    shape.PathKeys.Add(key);
                    shape.PathDisplays.Add(TextNorm.Clean(cell.Text));
                    PushLabel(context, cell, key, dataStart);
                }

                if (shape.PathKeys.Count == 0 && shape.DataCells.Count == 0) continue;

                if (shape.PathKeys.Count == 0)
                {
                    shape.HasLabel = false;
                    shape.Key = labelsOptional
                        ? "R" + (rows.Count + 1).ToString()
                        : blockKey + "|<БЕЗ ПОДПИСИ>#r" + gridRow.Index.ToString();
                    rows.Add(shape);
                    continue;
                }

                shape.HasLabel = true;
                for (int i = 0; i < context.Count; i++)
                {
                    shape.ChainKeys.Add(context[i].Key);
                    shape.ChainDisplays.Add(context[i].Display);
                }

                shape.DisplayPath = TextNorm.ToDisplayPath(shape.ChainDisplays);
                shape.Key = JoinChain(blockKey, shape.ChainKeys, shape.ChainKeys.Count);
                shape.ParentKey = JoinChain(blockKey, shape.ChainKeys, shape.ChainKeys.Count - 1);
                rows.Add(shape);
            }
            return rows;
        }

        /// <summary>
        /// Puts one label cell onto the context stack.
        ///
        /// • A continuation cell (vertical merge) is already on the stack from the row where its group
        ///   starts: it is not pushed again.
        /// • A breakdown marker («ИЗ НИХ», «В Т.Ч.») is a CHILD of the label next to it: it does not
        ///   replace a sibling at the same level, it only closes deeper levels.
        /// • Any other label replaces the labels at its level and below.
        /// • A full-width label («Всего», «… всего») is a total for the rows under it. A label that does
        ///   not cover the full width does not close such a total, so the breakdown below it keeps the total as parent.
        /// </summary>
        private static void PushLabel(List<LabelNode> context, GridCell cell, string key, int dataStart)
        {
            if (cell.Merge == VMergeKind.Continue && IsOnContext(context, cell.ColumnStart, key)) return;

            bool marker = IsBreakdownMarker(key);
            bool full = cell.ColumnStart == 0 && cell.ColumnEnd >= dataStart - 1;

            while (context.Count > 0)
            {
                LabelNode top = context[context.Count - 1];
                bool pop = marker
                    ? top.Start > cell.ColumnStart
                    : top.Start >= cell.ColumnStart && !(top.Full && !full);
                if (!pop) break;
                context.RemoveAt(context.Count - 1);
            }

            LabelNode node = new LabelNode();
            node.Start = cell.ColumnStart;
            node.Key = key;
            node.Display = TextNorm.Clean(cell.Text);
            node.Full = full;
            context.Add(node);
        }

        private static bool IsOnContext(List<LabelNode> context, int start, string key)
        {
            for (int i = 0; i < context.Count; i++)
            {
                if (context[i].Start == start && context[i].Key == key) return true;
            }
            return false;
        }

        /// <summary>
        /// Breakdown labels of the form: «из них», «в т.ч.», «в том числе», with or without colon and spaces.
        /// Checked on the compact key (see TextNorm.Key), so the prefixes have no spaces or punctuation.
        /// </summary>
        private static bool IsBreakdownMarker(string key)
        {
            return key.StartsWith("ИЗНИХ", StringComparison.Ordinal) ||
                   key.StartsWith("ВТЧ", StringComparison.Ordinal) ||
                   key.StartsWith("ВТОМЧИСЛЕ", StringComparison.Ordinal);
        }

        /// <summary>Block followed by the first <paramref name="count"/> chain keys, separated by '|'.</summary>
        private static string JoinChain(string block, List<string> chain, int count)
        {
            StringBuilder sb = new StringBuilder(block);
            for (int i = 0; i < count; i++)
            {
                if (sb.Length > 0) sb.Append('|');
                sb.Append(chain[i]);
            }
            return sb.ToString();
        }
    }
}
