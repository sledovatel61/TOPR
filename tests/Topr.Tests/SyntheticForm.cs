using System;
using System.Collections.Generic;

namespace Topr.Tests
{
    /// <summary>
    /// Synthetic form with the SAME SHAPE as the researched TOPR blank and deliberately
    /// invented labels: six body tables, four numeric ones, block rows, nested vMerge labels,
    /// repeated "ВСЕГО" in different blocks, merged data cells, a two-row header and a
    /// section 3.2 with '+' marks. No real data, no real wording beyond the structural idioms.
    /// </summary>
    public static class SyntheticForm
    {
        public const int ValuePositionsExpected = 247;   // cells marked "#"
        public const int NaPositionsExpected = 14;       // positions hidden inside merged cells
        public const int PositionsExpected = 261;

        public static List<TableSpec> Build()
        {
            List<TableSpec> tables = new List<TableSpec>();
            tables.Add(TitleTable());
            tables.Add(NumericActions());
            tables.Add(NumericCleared());
            tables.Add(NumericControl());
            tables.Add(TransposedMethodical());
            tables.Add(Themes());
            return tables;
        }

        private static TableSpec TitleTable()
        {
            TableSpec t = new TableSpec();
            t.Columns = 2;
            t.Rows.Add(Mk(SyntheticDocx.C("Приложение:"), SyntheticDocx.C("Синтетический бланк ТОПР")));
            return t;
        }

        private static List<CellSpec> Headers(string prefix, int count)
        {
            List<CellSpec> list = new List<CellSpec>();
            for (int i = 1; i <= count; i++) list.Add(SyntheticDocx.C(prefix + i.ToString("00")));
            return list;
        }

        private static List<CellSpec> Values(int count)
        {
            List<CellSpec> list = new List<CellSpec>();
            for (int i = 0; i < count; i++) list.Add(SyntheticDocx.V());
            return list;
        }

        /// <summary>
        /// Builds one row from single cells and from value blocks (CellSpec[]), in any order.
        /// C# does not flatten an array that sits between other arguments of a params call.
        /// </summary>
        private static RowSpec Mk(params object[] parts)
        {
            List<CellSpec> cells = new List<CellSpec>();
            for (int i = 0; i < parts.Length; i++)
            {
                CellSpec one = parts[i] as CellSpec;
                if (one != null) cells.Add(one);
                else cells.AddRange((CellSpec[])parts[i]);
            }
            return SyntheticDocx.R(cells.ToArray());
        }

        private static RowSpec Row(params CellSpec[] head)
        {
            return Mk(head);
        }

        private static RowSpec RowValues(int labelSpan, string label, int values)
        {
            List<CellSpec> cells = new List<CellSpec>();
            cells.Add(SyntheticDocx.C(label, labelSpan));
            cells.AddRange(Values(values));
            return Mk(cells.ToArray());
        }

        private static RowSpec RowValues(string label, int values, string merge)
        {
            List<CellSpec> cells = new List<CellSpec>();
            cells.Add(SyntheticDocx.C(label, 1, merge));
            cells.AddRange(Values(values));
            return Mk(cells.ToArray());
        }

        /// <summary>T2: 15 grid columns, 11 data columns, five blocks worth of rows.</summary>
        private static TableSpec NumericActions()
        {
            TableSpec t = new TableSpec();
            t.Columns = 15;

            List<CellSpec> header = new List<CellSpec>();
            header.Add(SyntheticDocx.C("КОЛИЧЕСТВО ВЫПОЛНЕННЫХ ДЕЙСТВИЙ", 4));
            header.AddRange(Headers("C", 11));
            t.Rows.Add(Mk(header.ToArray()));

            t.Rows.Add(SyntheticDocx.Band("БЛОК А", 15));
            t.Rows.Add(RowValues(4, "ВСЕГО", 11));
            t.Rows.Add(Mk(SyntheticDocx.C("ИЗ НИХ", 1, "restart"), SyntheticDocx.C("ПУНКТ 1", 3), ValueCells(11)));
            t.Rows.Add(Mk(SyntheticDocx.C("", 1, "cont"), SyntheticDocx.C("ПУНКТ 2", 3), ValueCells(11)));
            t.Rows.Add(Mk(SyntheticDocx.C("", 1, "cont"), SyntheticDocx.C("В Т.Ч.", 2), SyntheticDocx.C("МАЛОЛЕТНИХ", 1), ValueCells(11)));

            t.Rows.Add(SyntheticDocx.Band("БЛОК Б", 15));
            t.Rows.Add(RowValues(4, "ВСЕГО", 11));
            t.Rows.Add(Mk(SyntheticDocx.C("ИЗ НИХ", 1, "restart"), SyntheticDocx.C("ПРОШЛЫХ ЛЕТ", 3), ValueCells(11)));

            // horizontally merged data cell: covers C01 + C02, empty, never summed
            t.Rows.Add(Mk(SyntheticDocx.C("СТ. 131 ВСЕГО", 4), SyntheticDocx.D("", 2, "restart"), ValueCells(9)));
            // vertically merged data cell pair
            t.Rows.Add(Mk(SyntheticDocx.C("СТ. 132 ВСЕГО", 4), SyntheticDocx.D("", 1, "restart"), ValueCells(10)));
            // The same own labels as the first "ИЗ НИХ / ПРОШЛЫХ ЛЕТ" of block Б, but under another total
            // («СТ. 132 ВСЕГО»). Only the parent context keeps the two rows apart - as in the real form.
            t.Rows.Add(Mk(SyntheticDocx.C("ИЗ НИХ"), SyntheticDocx.C("ПРОШЛЫХ ЛЕТ", 3), SyntheticDocx.D("", 1, "cont"), ValueCells(10)));

            return t;
        }

        /// <summary>T3: 11 grid columns, 8 data columns, four blocks, repeated "ВСЕГО".</summary>
        private static TableSpec NumericCleared()
        {
            TableSpec t = new TableSpec();
            t.Columns = 11;

            List<CellSpec> header = new List<CellSpec>();
            header.Add(SyntheticDocx.C("РАСКРЫТО ПРЕСТУПЛЕНИЙ", 3));
            header.AddRange(Headers("D", 8));
            t.Rows.Add(Mk(header.ToArray()));

            t.Rows.Add(SyntheticDocx.Band("НАПРАВЛЕНИЕ 1", 11));
            t.Rows.Add(RowValues(3, "ВСЕГО", 8));
            t.Rows.Add(Mk(SyntheticDocx.C("ИЗ НИХ:", 1, "restart"), SyntheticDocx.C("С УЧАСТИЕМ", 2), ValueCells(8)));

            t.Rows.Add(SyntheticDocx.Band("НАПРАВЛЕНИЕ 2", 11));
            t.Rows.Add(RowValues(3, "ВСЕГО", 8));
            t.Rows.Add(Mk(SyntheticDocx.C("ИЗ НИХ:", 1, "restart"), SyntheticDocx.C("С УЧАСТИЕМ", 2), ValueCells(8)));

            t.Rows.Add(SyntheticDocx.Band("НАПРАВЛЕНИЕ 3", 11));
            t.Rows.Add(RowValues(3, "ВСЕГО", 8));

            t.Rows.Add(SyntheticDocx.Band("ПРИНЯТО К ПРОИЗВОДСТВУ (БЕЗ ПОВТОРНЫХ)", 11));
            t.Rows.Add(RowValues(3, "ВСЕГО", 8));
            t.Rows.Add(Mk(SyntheticDocx.C("ИЗ НИХ:", 1, "restart"), SyntheticDocx.C("ОКОНЧЕНО", 2), ValueCells(8)));
            t.Rows.Add(Mk(SyntheticDocx.C("", 1, "cont"), SyntheticDocx.C("В Т.Ч. В СУД", 2), ValueCells(8)));

            return t;
        }

        /// <summary>T4: 14 grid columns, 8 data columns, nested labels and merged data cells.</summary>
        private static TableSpec NumericControl()
        {
            TableSpec t = new TableSpec();
            t.Columns = 14;

            List<CellSpec> header = new List<CellSpec>();
            header.Add(SyntheticDocx.C("", 6));
            header.AddRange(Headers("E", 8));
            t.Rows.Add(Mk(header.ToArray()));

            t.Rows.Add(SyntheticDocx.Band("ИЗУЧЕНО УГОЛОВНЫХ ДЕЛ", 14));
            t.Rows.Add(Mk(SyntheticDocx.C("ИЗ НИХ:", 1, "restart"), SyntheticDocx.C("В ПРОИЗВОДСТВЕ", 5), ValueCells(8)));
            t.Rows.Add(Mk(SyntheticDocx.C("", 1, "cont"), SyntheticDocx.C("В Т.Ч.", 2), SyntheticDocx.C("ПРОШЛЫХ ЛЕТ", 3), ValueCells(8)));
            t.Rows.Add(Mk(SyntheticDocx.C("", 1, "cont"), SyntheticDocx.C("ПРИОСТАНОВЛЕННЫХ", 5), ValueCells(8)));
            t.Rows.Add(Mk(SyntheticDocx.C("", 1, "cont"), SyntheticDocx.C("В Т.Ч. ПРИОСТАНОВЛЕННЫХ", 2, "restart"), SyntheticDocx.C("ПЕРВИЧНО", 3), ValueCells(8)));
            t.Rows.Add(Mk(SyntheticDocx.C("", 1, "cont"), SyntheticDocx.C("", 2, "cont"), SyntheticDocx.C("ПРОШЛЫХ ЛЕТ", 3), ValueCells(8)));

            t.Rows.Add(SyntheticDocx.Band("ДАНО РЕКОМЕНДАЦИЙ", 14));
            t.Rows.Add(RowValues(6, "ПОДГОТОВЛЕНО ЗАКЛЮЧЕНИЙ", 8));
            t.Rows.Add(Mk(SyntheticDocx.C("ИЗ НИХ:", 1, "restart"), SyntheticDocx.C("ПОВТОРНО", 5), ValueCells(8)));

            t.Rows.Add(SyntheticDocx.Band("МАТЕРИАЛЫ ПРОВЕРОК", 14));
            t.Rows.Add(Mk(SyntheticDocx.C("ВСЕГО", 6), SyntheticDocx.D("", 1, "restart"), ValueCells(3), SyntheticDocx.D("", 4, "restart")));
            t.Rows.Add(Mk(SyntheticDocx.C("ДАНО РЕКОМЕНДАЦИЙ", 6), SyntheticDocx.D("", 1, "cont"), ValueCells(3), SyntheticDocx.D("", 4, "cont")));

            return t;
        }

        /// <summary>T5: transposed table, two header rows, one data row with 26 positions.</summary>
        private static TableSpec TransposedMethodical()
        {
            TableSpec t = new TableSpec();
            t.Columns = 27;

            List<CellSpec> header0 = new List<CellSpec>();
            header0.Add(SyntheticDocx.C("", 1, "restart"));
            header0.Add(SyntheticDocx.C("H01", 1, "restart"));
            header0.Add(SyntheticDocx.C("ИЗ НИХ:", 2));
            header0.Add(SyntheticDocx.C("H02", 1, "restart"));
            header0.Add(SyntheticDocx.C("ИЗ НИХ:", 2));
            for (int i = 3; i <= 22; i++) header0.Add(SyntheticDocx.C("H" + i.ToString("00")));
            t.Rows.Add(Mk(header0.ToArray()));

            List<CellSpec> header1 = new List<CellSpec>();
            header1.Add(SyntheticDocx.C("", 1, "cont"));
            header1.Add(SyntheticDocx.C("", 1, "cont"));
            header1.Add(SyntheticDocx.C("ПОДПУНКТ А"));
            header1.Add(SyntheticDocx.C("ПОДПУНКТ Б"));
            header1.Add(SyntheticDocx.C("", 1, "cont"));
            header1.Add(SyntheticDocx.C("ПОДПУНКТ В"));
            header1.Add(SyntheticDocx.C("ПОДПУНКТ Г"));
            for (int i = 3; i <= 22; i++) header1.Add(SyntheticDocx.C("L" + i.ToString("00")));
            t.Rows.Add(Mk(header1.ToArray()));

            List<CellSpec> data = new List<CellSpec>();
            data.Add(SyntheticDocx.C("ВСЕГО"));
            data.AddRange(Values(26));
            t.Rows.Add(Mk(data.ToArray()));

            return t;
        }

        /// <summary>T6 / section 3.2: free list of themes with three '+' columns.</summary>
        private static TableSpec Themes()
        {
            TableSpec t = new TableSpec();
            t.Columns = 4;
            t.Rows.Add(Mk(
                SyntheticDocx.C("НАЗВАНИЕ ТЕМЫ"),
                SyntheticDocx.C("ИНФОРМ. ПИСЬМО"),
                SyntheticDocx.C("ОБЗОР"),
                SyntheticDocx.C("МЕТОД. РЕКОМЕНДАЦИИ")));
            t.Rows.Add(Mk(SyntheticDocx.C("ТЕМА 1"), SyntheticDocx.C("+"), SyntheticDocx.C(""), SyntheticDocx.C("")));
            t.Rows.Add(Mk(SyntheticDocx.C("ТЕМА 2"), SyntheticDocx.C(""), SyntheticDocx.C("+"), SyntheticDocx.C("+")));
            t.Rows.Add(Mk(SyntheticDocx.C(""), SyntheticDocx.C(""), SyntheticDocx.C(""), SyntheticDocx.C("")));
            return t;
        }

        private static CellSpec[] ValueCells(int count)
        {
            return Values(count).ToArray();
        }

        /// <summary>Constants used by the tests.</summary>
        public static Func<int, int, int, string> Constant(string value)
        {
            return delegate (int t, int r, int o) { return value; };
        }

        public static Func<int, int, int, string> Ordinal()
        {
            return delegate (int t, int r, int o) { return (o + 1).ToString(); };
        }

        /// <summary>
        /// Swaps two header labels of one table. The data stay in their physical cells, so the
        /// reader must attach them to the labels - not to the column order.
        /// </summary>
        public static void SwapHeaderCells(List<TableSpec> tables, int tableIndex, int cellA, int cellB)
        {
            RowSpec header = tables[tableIndex].Rows[0];
            string tmp = header.Cells[cellA].Text;
            header.Cells[cellA].Text = header.Cells[cellB].Text;
            header.Cells[cellB].Text = tmp;
        }

        /// <summary>Rename one row label (to test quarantine + manual binding).</summary>
        public static void RenameRow(List<TableSpec> tables, int tableIndex, int rowIndex, int cellIndex, string newText)
        {
            tables[tableIndex].Rows[rowIndex].Cells[cellIndex].Text = newText;
        }

        /// <summary>Append a foreign table that has nothing to do with the approved form.</summary>
        public static void AddForeignTable(List<TableSpec> tables)
        {
            TableSpec t = new TableSpec();
            t.Columns = 3;
            t.Rows.Add(Mk(SyntheticDocx.C("ЧУЖАЯ ТАБЛИЦА"), SyntheticDocx.C("X"), SyntheticDocx.C("Y")));
            t.Rows.Add(Mk(SyntheticDocx.C("заметка"), SyntheticDocx.C("1"), SyntheticDocx.C("2")));
            tables.Add(t);
        }
    }
}
