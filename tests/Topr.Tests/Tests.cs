using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Topr.Core;

namespace Topr.Tests
{
    public static class Check
    {
        public static int Passed;
        public static readonly List<string> Failures = new List<string>();

        public static void True(bool condition, string message)
        {
            if (condition) { Passed++; return; }
            Failures.Add(message);
            Console.WriteLine("    FAIL: " + message);
        }

        public static void False(bool condition, string message)
        {
            True(!condition, message);
        }

        public static void Equal(long expected, long actual, string message)
        {
            True(expected == actual, message + " (ожидалось " + expected + ", получено " + actual + ")");
        }

        public static void Equal(string expected, string actual, string message)
        {
            True(string.Equals(expected, actual, StringComparison.Ordinal),
                 message + " (ожидалось «" + expected + "», получено «" + actual + "»)");
        }

        public static void Contains(string haystack, string needle, string message)
        {
            bool ok = haystack != null && haystack.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0;
            True(ok, message + " (не найдено «" + needle + "» в тексте длиной " +
                     (haystack == null ? 0 : haystack.Length) + ")");
        }

        public static void NoThrow(string what, Action action)
        {
            try { action(); Passed++; }
            catch (Exception ex) { Failures.Add(what + ": исключение " + ex.GetType().Name + ": " + ex.Message); Console.WriteLine("    FAIL: " + what + ": " + ex.Message); }
        }
    }

    public static class Program
    {
        private static string _root;

        public static int Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;
            _root = Path.Combine(Path.GetTempPath(), "topr-pilot-tests-" + Guid.NewGuid().ToString("N").Substring(0, 8));
            Directory.CreateDirectory(_root);

            Console.WriteLine("TOPR pilot: synthetic test suite");
            Console.WriteLine("Временная папка: " + _root);
            Console.WriteLine("Реальных бланков не используется: все DOCX генерируются в коде.");
            Console.WriteLine();

            Run("1. Структура шаблона (6 таблиц / 4 числовых, ключи уникальны)", TestTemplateStructure);
            Run("2. Два отчёта с разными числами -> тестовая сумма", TestTwoReportsSum);
            Run("3. Повторные «ВСЕГО» в разных блоках", TestRepeatedTotals);
            Run("4. Объединённые ячейки не суммируются", TestMergedCells);
            Run("5. Явный 0 / пусто / не число", TestZeroEmptyInvalid);
            Run("6. Перестановка колонок (обратный порядок данных)", TestColumnPermutation);
            Run("7. Чужая таблица в документе", TestForeignTable);
            Run("8. Обратное чтение итогового DOCX", TestRoundTrip);
            Run("9. Экспорт не затирает исходники", TestExportNeverOverwrites);
            Run("10. Дубли по хешу и две редакции одной зоны", TestDuplicatesAndEditions);
            Run("11. Повреждённые документы", TestCorruptDocuments);
            Run("12. XXE / DTD во входном XML", TestXxeRefused);
            Run("13. Настоящий .doc 97-2003 (без имитации поддержки)", TestLegacyDoc);
            Run("14. Строгий разбор чисел", TestStrictNumbers);
            Run("15. Раздел 3.2 переносится строками тем по категориям", TestThemesCarried);
            Run("16. Неопознанная строка: изоляция и разрешение привязкой", TestRowBindingResolution);
            Run("17. CSV-протокол и защита от формул", TestCsvProtocol);
            Run("18. Простой сценарий: аргументы, блокировки, свод в новый файл", TestQuickRun);
            Run("19. Полугодия, предустановки и папка по периоду между запусками", TestPeriodsAndFolders);
            Run("20. Числовые ячейки A/B: берётся B, Raw сохраняется", TestPairFormat);
            Run("21. Ключи строк: пробелы и знаки не меняют идентичность, коллизии блокируются", TestCompactKeys);
            Run("22. Старый .doc: исходный файл не меняется, без Word — понятная ошибка", TestLegacyDocNoChange);
            Run("23. Текст ячейки: runs склеиваются без пробела, реальные разделители сохраняются", TestCellText);
            Run("24. Лишнее число в подписи и строка-итог: диагноз без подстановки", TestLabelDiagnostics);
            Run("25. Пустые распознанные ячейки = 0 по умолчанию; протокол EMPTY; неизвестное блокирует", TestEmptyCellsAreZero);
            Run("26. Итог без подписи и «0» в подписи: сопоставление по блоку, графам и детям; прочее блокирует", TestTotalAliases);
            Run("27. Секционная полоса с хвостовым числом за сеткой: не неузнанная строка, число изолировано с сырым текстом", TestSectionBandTrailer);
            Run("28. Пропавшая строка бланка: сводка называет строку по подписи, структура не скрыта", TestStructureDiagnostics);
            Run("29. Полоса разделов по ширине именованных граф, а не по tblGrid: хвост 1/3 не назначается графе", TestBandByNamedWidth);
            Run("30. Сдвиг границ шапки и данных: 2→2 внутри совпадающего диапазона сопоставляется по порядку", TestShiftedPairTwoByTwo);
            Run("31. Одна физическая ячейка на две графы при сдвиге: без сопоставления, обе графы блокируются", TestShiftedBlockedWhenMerged);
            Run("32. Отметка без цифр («/»): пропуск с текстом в протоколе, не ноль; свод неполный только если у поля нет значения", TestDigitFreeMarkSkipped);
            Run("33. Запись с цифрами и ошибкой («7/») остаётся неизвестной и блокирует", TestDigitBearingMistakeBlocks);
            Run("34. Текст без цифр («abc» и «/») пропускается в обоих режимах, не блокирует, протокол сохраняет текст", TestDigitFreeTextSkippedBothModes);
            Run("35. Одно неподтверждённое число: блокирует отдельно, подтверждается только точная позиция, свод НЕПОЛНЫЙ", TestIsolatedConfirmedByField);
            Run("36. Хвост за подписанной сеткой после полноширинной полосы: проигнорирован, не блокирует, итог не меняет, в протоколе с сырым текстом", TestBandTrailerIgnoredInFilledMode);
            Run("37. Место проблемы: физический номер таблицы (не T#) при лишней таблице, строка, подпись, ячейка, сырой текст", TestSourceLocationPhysical);
            Run("38. Пропавшая строка: указана только таблица; Word без файла не даёт страницу", TestMissingRowLocated);
            Run("39. Раздел 3.2: несколько «+» в строке; неизвестный знак блокирует и не сдвигается", TestThemesMultiMark);
            Run("40. Раздел 3.2: перестановка граф сопоставляется по заголовкам", TestThemesReordered);
            Run("41. Раздел 3.2: отсутствующая графа не угадывается; безымянная графа с «+» блокирует", TestThemesMissingColumn);
            Run("42. Раздел 3.2: экспорт шести строк тем, шесть таблиц, перенос строк", TestThemesExportRows);
            Run("43. Раздел 3.2: объединённый «+» (по горизонтали и по вертикали) блокируется и не дублируется", TestThemesMergedMark);
            Run("44. Раздел 3.2: учебная строка «Например» не переносится вместе с «+»", TestThemesExampleRowSkipped);
            Run("45. Раздел 3.2: в Word перед каждой темой красный «ФИО: » и источник; текст темы и «+» как раньше", TestThemeSourcePrefixRed);
            Run("46. Word без служебного абзаца «ТЕСТОВЫЙ СВОД»; маркер и сведения — в протоколе", TestNoTestLineInWordCopy);
            Run("47. ФИО для общего имени файла — из подписи в шапке; расхождение помечено", TestThemeSourceFromHeader);

            Console.WriteLine();
            Console.WriteLine("Пройдено проверок: " + Check.Passed + ", ошибок: " + Check.Failures.Count);
            if (Check.Failures.Count > 0)
            {
                Console.WriteLine("ОШИБКИ:");
                for (int i = 0; i < Check.Failures.Count; i++) Console.WriteLine("  - " + Check.Failures[i]);
                return 1;
            }

            try { Directory.Delete(_root, true); }
            catch (Exception) { /* temp folder, safe to leave */ }
            Console.WriteLine("ВСЁ ЗЕЛЁНОЕ.");
            return 0;
        }

        private static void Run(string name, Action test)
        {
            Console.WriteLine("== " + name);
            int before = Check.Failures.Count;
            try
            {
                test();
            }
            catch (Exception ex)
            {
                Check.Failures.Add(name + ": исключение " + ex.GetType().Name + ": " + ex.Message);
                Console.WriteLine("    FAIL: исключение " + ex.GetType().Name + ": " + ex.Message);
            }
            Console.WriteLine(Check.Failures.Count == before ? "   ok" : "   есть ошибки");
        }

        private static string Folder(string name)
        {
            string path = Path.Combine(_root, name);
            Directory.CreateDirectory(path);
            return path;
        }

        private static string MakeTemplate(string folder)
        {
            string path = Path.Combine(folder, "template.docx");
            SyntheticDocx.Save(path, "Синтетический бланк", SyntheticForm.Build(), SyntheticForm.Constant("0"));
            return path;
        }

        private static string MakeReport(string folder, string name, Func<int, int, int, string> values)
        {
            string path = Path.Combine(folder, name);
            SyntheticDocx.Save(path, "Синтетический бланк", SyntheticForm.Build(), values);
            return path;
        }

        private static AcceptedZone Accept(string zone, string version, ZoneReading reading)
        {
            AcceptedZone az = new AcceptedZone();
            az.Zone = zone;
            az.Version = version;
            az.FilePath = reading.FilePath;
            az.Reading = reading;
            return az;
        }

        // ---------------------------------------------------------------- 1
        private static void TestTemplateStructure()
        {
            string folder = Folder("tpl");
            string path = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(path);

            Check.True(model.IsValid, "шаблон должен быть валиден: " + Issue.FormatAll(model.Issues));
            Check.Equal(6, model.Tables.Count, "шесть таблиц в body");
            Check.Equal(4, model.NumericTables.Count, "четыре числовых таблицы");
            Check.Equal(11, model.FindTable("T2").Columns.Count, "T2: 11 колонок");
            Check.Equal(8, model.FindTable("T3").Columns.Count, "T3: 8 колонок");
            Check.Equal(8, model.FindTable("T4").Columns.Count, "T4: 8 колонок");
            Check.Equal(26, model.FindTable("T5").Columns.Count, "T5: 26 колонок (транспонированная)");
            Check.Equal(9, model.FindTable("T2").Rows.Count, "T2: 9 строк данных");
            Check.Equal(3, model.ThemesTable.Columns.Count, "T6: три колонки «+»");
            Check.Equal(SyntheticForm.ValuePositionsExpected, model.SummablePositionCount, "счётных позиций");
            Check.Equal(SyntheticForm.PositionsExpected, model.LogicalPositionCount, "всего логических позиций");
            Check.Equal(SyntheticForm.NaPositionsExpected,
                        model.LogicalPositionCount - model.SummablePositionCount, "структурно объединённых позиций");

            // No duplicate row keys anywhere: repeated "ВСЕГО" must be distinguishable.
            for (int t = 0; t < model.Tables.Count; t++)
            {
                TableModel table = model.Tables[t];
                List<string> seen = new List<string>();
                bool dup = false;
                for (int r = 0; r < table.Rows.Count; r++)
                {
                    if (seen.Contains(table.Rows[r].Key)) dup = true;
                    seen.Add(table.Rows[r].Key);
                }
                Check.False(dup, table.TableKey + ": ключи строк уникальны");
                Check.False(table.Ambiguous, table.TableKey + ": структура не помечена как неоднозначная");
            }

            // Regression from the real form: «ИЗ НИХ / ПРОШЛЫХ ЛЕТ» appears under «ВСЕГО» and again under
            // «СТ. 132 ВСЕГО» inside one block. The same own labels must stay two rows, and the key must
            // carry the parent total.
            TableModel t2 = model.FindTable("T2");
            int underTotal = 0;
            int underStretch = 0;
            for (int r = 0; r < t2.Rows.Count; r++)
            {
                string k = t2.Rows[r].Key;
                if (k == "БЛОКБ|ВСЕГО|ИЗНИХ|ПРОШЛЫХЛЕТ") underTotal++;
                if (k == "БЛОКБ|СТ132ВСЕГО|ИЗНИХ|ПРОШЛЫХЛЕТ") underStretch++;
            }
            Check.Equal(1, underTotal, "родитель «ВСЕГО» попадает в ключ строки «ИЗ НИХ / ПРОШЛЫХ ЛЕТ»");
            Check.Equal(1, underStretch, "родитель «СТ. 132 ВСЕГО» попадает в ключ строки «ИЗ НИХ / ПРОШЛЫХ ЛЕТ»");

            Check.True(model.Signature.Length == 64, "подпись шаблона — sha256");
            Check.True(model.Tables[0].Role == TableRole.Service, "T1 — служебная шапка");
            Check.True(model.Tables[5].Role == TableRole.Themes, "T6 — раздел 3.2");
        }

        // ---------------------------------------------------------------- 2
        private static void TestTwoReportsSum()
        {
            string folder = Folder("two");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);
            Check.True(model.IsValid, "шаблон валиден");

            string a = MakeReport(folder, "zone-a.docx", SyntheticForm.Constant("2"));
            string b = MakeReport(folder, "zone-b.docx", SyntheticForm.Constant("3"));

            ZoneReading ra = ReportReader.Read(a, model, null);
            ZoneReading rb = ReportReader.Read(b, model, null);
            Check.True(ra.Readable && rb.Readable, "оба отчёта прочитаны");
            Check.True(ra.StructureComplete, "структура первого отчёта полная: " + Issue.FormatAll(ra.Issues));
            Check.Equal(0, ra.IsolatedCount, "первый отчёт без изолированных позиций");

            List<AcceptedZone> zones = new List<AcceptedZone>();
            zones.Add(Accept("01", "v1", ra));
            zones.Add(Accept("02", "v1", rb));

            PilotSummary summary = SummaryEngine.Build(model, zones, "2025-Q4");
            Check.Equal(0, summary.Issues.CountOf(Severity.Error), "свод без ошибок");
            Check.Equal(SyntheticForm.ValuePositionsExpected, summary.SummablePositions, "счётных позиций в своде");
            Check.Contains(summary.MarkerLine, "ТЕСТОВЫЙ", "свод помечен как тестовый");
            Check.False(PilotSummary.AdditivityApproved, "карта аддитивности не утверждена");

            int checkedFields = 0;
            for (int i = 0; i < summary.Fields.Count; i++)
            {
                FieldAggregate f = summary.Fields[i];
                if (f.StructuralNa) continue;
                Check.Equal(5, f.Sum, "поле " + f.FieldKey + " = 2 + 3");
                Check.Equal(2, f.Included, "поле " + f.FieldKey + ": учтено 2 зоны");
                checkedFields++;
            }
            Check.Equal(SyntheticForm.ValuePositionsExpected, checkedFields, "проверены все счётные поля");
        }

        // ---------------------------------------------------------------- 3
        private static void TestRepeatedTotals()
        {
            string folder = Folder("totals");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            string report = MakeReport(folder, "zone.docx", SyntheticForm.Ordinal());
            ZoneReading reading = ReportReader.Read(report, model, null);

            List<AcceptedZone> zones = new List<AcceptedZone>();
            zones.Add(Accept("01", "v1", reading));
            PilotSummary summary = SummaryEngine.Build(model, zones, "2025-Q4");

            List<FieldAggregate> totals = new List<FieldAggregate>();
            for (int i = 0; i < summary.Fields.Count; i++)
            {
                FieldAggregate f = summary.Fields[i];
                if (f.TableKey == "T2" && f.ColumnKey == "C01" && f.RowDisplay == "ВСЕГО") totals.Add(f);
            }
            Check.Equal(2, totals.Count, "в T2 два «ВСЕГО» в разных блоках — это два разных поля");
            Check.True(totals.Count == 2 && totals[0].RowKey != totals[1].RowKey, "ключи двух «ВСЕГО» различаются");
            Check.True(totals.Count == 2 && totals[0].Block != totals[1].Block, "«ВСЕГО» относятся к разным блокам");
            if (totals.Count == 2)
            {
                Check.Equal(1, totals[0].Sum, "первое «ВСЕГО»: C01 = 1");
                Check.Equal(1, totals[1].Sum, "второе «ВСЕГО»: C01 = 1");
            }
        }

        // ---------------------------------------------------------------- 4
        private static void TestMergedCells()
        {
            string folder = Folder("merge");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            string report = MakeReport(folder, "zone.docx", SyntheticForm.Constant("9"));
            ZoneReading reading = ReportReader.Read(report, model, null);

            int naReadings = 0;
            for (int i = 0; i < reading.Cells.Count; i++)
            {
                if (reading.Cells[i].State == ValueState.StructuralNa) naReadings++;
            }
            Check.True(naReadings > 0, "в отчёте есть структурно объединённые ячейки");
            Check.Equal(0, reading.CountOf(ValueState.MergeMismatch), "объединения совпадают с шаблоном");

            List<AcceptedZone> zones = new List<AcceptedZone>();
            zones.Add(Accept("01", "v1", reading));
            PilotSummary summary = SummaryEngine.Build(model, zones, "2025-Q4");

            int naFields = 0;
            for (int i = 0; i < summary.Fields.Count; i++)
            {
                FieldAggregate f = summary.Fields[i];
                if (!f.StructuralNa) continue;
                naFields++;
                Check.Equal(0, f.Sum, "объединённая позиция не суммируется: " + f.FieldKey);
                Check.Equal(0, f.Included, "объединённая позиция не учитывается: " + f.FieldKey);
            }
            Check.True(naFields > 0, "в своде есть структурно неприменимые поля");
            Check.Equal(SyntheticForm.NaPositionsExpected, summary.NaPositions, "позиций внутри объединений");
            Check.Equal(SyntheticForm.ValuePositionsExpected, summary.SummablePositions, "счётных позиций");
        }

        // ---------------------------------------------------------------- 5
        private static void TestZeroEmptyInvalid()
        {
            string folder = Folder("states");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            Func<int, int, int, string> values = delegate (int t, int r, int o)
            {
                if (o == 0) return "";
                if (o == 1) return "0";
                if (o == 2) return "abc";
                if (o == 3) return "-3";
                if (o == 4) return "5,0";
                return "7";
            };

            string report = MakeReport(folder, "zone.docx", values);
            ZoneReading reading = ReportReader.Read(report, model, null);
            Check.True(reading.Readable, "отчёт прочитан");

            TableModel t2 = model.FindTable("T2");
            RowModel total = null;
            for (int i = 0; i < t2.Rows.Count; i++)
            {
                if (t2.Rows[i].DisplayPath == "ВСЕГО") { total = t2.Rows[i]; break; }
            }
            Check.True(total != null, "строка «ВСЕГО» найдена");

            CellModel c1 = FindColumnCell(model, total, "C01");
            CellModel c2 = FindColumnCell(model, total, "C02");
            CellModel c3 = FindColumnCell(model, total, "C03");
            CellModel c4 = FindColumnCell(model, total, "C04");
            CellModel c5 = FindColumnCell(model, total, "C05");
            CellModel c6 = FindColumnCell(model, total, "C06");

            Check.True(c1 != null && c2 != null && c3 != null, "позиции C01..C06 найдены");
            if (c1 == null || c2 == null || c3 == null || c4 == null || c5 == null || c6 == null) return;

            Check.True(reading.FindReading(c1.FieldKey).State == ValueState.Empty, "C01: пусто, а не 0");
            Check.True(reading.FindReading(c2.FieldKey).State == ValueState.Zero, "C02: явный 0");
            Check.True(reading.FindReading(c3.FieldKey).State == ValueState.SkippedText, "C03: текст без цифр — пропуск, не ноль");
            Check.True(reading.FindReading(c4.FieldKey).State == ValueState.InvalidText, "C04: отрицательное изолировано");
            Check.True(reading.FindReading(c5.FieldKey).State == ValueState.InvalidText, "C05: «5,0» изолировано");
            Check.True(reading.FindReading(c6.FieldKey).State == ValueState.Number, "C06: обычное число");
            Check.Equal(7, reading.FindReading(c6.FieldKey).Number, "C06 = 7");

            List<AcceptedZone> zones = new List<AcceptedZone>();
            zones.Add(Accept("01", "v1", reading));
            PilotSummary summary = SummaryEngine.Build(model, zones, "2025-Q4");

            FieldAggregate f1 = FindField(summary, c1.FieldKey);
            FieldAggregate f2 = FindField(summary, c2.FieldKey);
            FieldAggregate f3 = FindField(summary, c3.FieldKey);
            Check.True(f1 != null && f2 != null && f3 != null, "поля свода найдены");
            if (f1 == null || f2 == null || f3 == null) return;

            Check.Equal(0, f1.Sum, "пустая ячейка не даёт 0 в сумме");
            Check.Equal(0, f1.Included, "пустая ячейка не учитывается");
            Check.Equal(1, f1.Empties, "пустая ячейка учтена как «пусто»");

            Check.Equal(0, f2.Sum, "явный 0 даёт 0");
            Check.Equal(1, f2.Included, "явный 0 учитывается как значение");
            Check.Equal(1, f2.Zeros, "явный 0 учтён как 0");

            Check.Equal(0, f3.Sum, "текст не суммируется");
            Check.Equal(0, f3.Included, "текст без цифр не учитывается");
            Check.Equal(1, f3.Skipped, "текст без цифр пропущен");
            Check.Equal(0, f3.Isolated, "пропуск не считается изолированным значением");
        }

        private static CellModel FindColumnCell(TemplateModel model, RowModel row, string columnKey)
        {
            if (row == null) return null;
            for (int i = 0; i < row.Cells.Count; i++)
            {
                if (row.Cells[i].ColumnKey == columnKey) return row.Cells[i];
            }
            return null;
        }

        private static FieldAggregate FindField(PilotSummary summary, string fieldKey)
        {
            for (int i = 0; i < summary.Fields.Count; i++)
            {
                if (summary.Fields[i].FieldKey == fieldKey) return summary.Fields[i];
            }
            return null;
        }

        // ---------------------------------------------------------------- 6
        private static void TestColumnPermutation()
        {
            string folder = Folder("perm");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            string normal = MakeReport(folder, "normal.docx", SyntheticForm.Ordinal());

            // Column order changed: the labels of D01 and D08 are swapped in the header, while the
            // numbers stay in their physical cells. Values must follow the labels.
            List<TableSpec> reversed = SyntheticForm.Build();
            SyntheticForm.SwapHeaderCells(reversed, 2, 1, 8); // T3: header cells 1..8 are D01..D08
            string permutedPath = Path.Combine(folder, "permuted.docx");
            SyntheticDocx.Save(permutedPath, "Синтетический бланк", reversed, SyntheticForm.Ordinal());

            ZoneReading rn = ReportReader.Read(normal, model, null);
            ZoneReading rp = ReportReader.Read(permutedPath, model, null);
            Check.True(rn.Readable && rp.Readable, "оба отчёта прочитаны");
            Check.Equal(0, rp.CountOf(ValueState.MergeMismatch), "перестановка не ломает объединения");

            TableModel t3 = model.FindTable("T3");
            RowModel row = null;
            for (int i = 0; i < t3.Rows.Count; i++)
            {
                if (t3.Rows[i].DisplayPath == "ВСЕГО" && t3.BlockOrder.Count > 0 && t3.Rows[i].Block == t3.BlockOrder[0])
                {
                    row = t3.Rows[i];
                    break;
                }
            }
            Check.True(row != null, "строка «ВСЕГО» первого блока T3 найдена");
            if (row == null) return;

            CellModel d1 = FindColumnCell(model, row, "D01");
            CellModel d8 = FindColumnCell(model, row, "D08");
            Check.True(d1 != null && d8 != null, "колонки D01 и D08 найдены");

            Check.Equal(1, rn.FindReading(d1.FieldKey).Number, "обычный файл: D01 = 1");
            Check.Equal(8, rn.FindReading(d8.FieldKey).Number, "обычный файл: D08 = 8");
            Check.Equal(8, rp.FindReading(d1.FieldKey).Number, "переставленный файл: D01 = 8 (по подписи, не по индексу)");
            Check.Equal(1, rp.FindReading(d8.FieldKey).Number, "переставленный файл: D08 = 1 (по подписи, не по индексу)");
        }

        // ---------------------------------------------------------------- 7
        private static void TestForeignTable()
        {
            string folder = Folder("foreign");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            List<TableSpec> spec = SyntheticForm.Build();
            SyntheticForm.AddForeignTable(spec);
            string reportPath = Path.Combine(folder, "foreign.docx");
            SyntheticDocx.Save(reportPath, "Синтетический бланк", spec, SyntheticForm.Constant("4"));

            ZoneReading reading = ReportReader.Read(reportPath, model, null);
            Check.True(reading.Readable, "отчёт с чужой таблицей читается");
            Check.Equal(4, reading.TablesMatched, "все четыре числовые таблицы найдены");

            bool foreignReported = false;
            for (int i = 0; i < reading.Issues.Count; i++)
            {
                if (reading.Issues[i].Code == "foreign-table") foreignReported = true;
            }
            Check.True(foreignReported, "чужая таблица отмечена");

            List<AcceptedZone> zones = new List<AcceptedZone>();
            zones.Add(Accept("01", "v1", reading));
            PilotSummary summary = SummaryEngine.Build(model, zones, "2025-Q4");
            Check.Equal(SyntheticForm.ValuePositionsExpected, summary.SummablePositions, "чужая таблица не добавила позиций");

            int withData = 0;
            for (int i = 0; i < summary.Fields.Count; i++) if (summary.Fields[i].HasSum) withData++;
            Check.Equal(SyntheticForm.ValuePositionsExpected, withData, "считаются только позиции своей таблицы");
        }

        // ---------------------------------------------------------------- 8
        private static string ProblemsText(QuickRunResult result)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < result.Problems.Count; i++)
            {
                sb.Append(result.Problems[i].FileName).Append(" | ").Append(result.Problems[i].Problem)
                  .Append(" | ").Append(result.Problems[i].Action).Append('\n');
            }
            return sb.ToString();
        }

        private static void TestQuickRun()
        {
            // Command line: pre-fill only, quotes and both spellings.
            QuickArgs qa = QuickArgs.Parse(new string[] { "--input", "a b", "--output=c", "--period", "II полугодие 2026", "--template", "\"t.docx\"", "--x" });
            Check.Equal("a b", qa.Input, "--input");
            Check.Equal("c", qa.Output, "--output=");
            Check.Equal("II полугодие 2026", qa.Period, "--period");
            Check.Equal("t.docx", qa.Template, "--template в кавычках");
            Check.Equal(1, qa.Unknown.Count, "неизвестный ключ отмечен");

            // Default period: current half-year, without a year (two half-years only; see test 19).
            DateTime today = new DateTime(2026, 12, 29);
            Check.Equal("II полугодие", QuickRun.HalfYearLabel(today), "текущее полугодие");

            // Zone numbers from file names, normalised.
            Check.Equal(1, QuickRun.ZoneNumberFromFileName("Зона 1.docx"), "Зона 1");
            Check.Equal(1, QuickRun.ZoneNumberFromFileName("зона_01 копия.docx"), "зона_01 = зона 1 после нормализации");
            Check.Equal(-1, QuickRun.ZoneNumberFromFileName("отчёт март.docx"), "без номера зоны");

            // A period name must be a safe folder name.
            Check.Equal("II полугодие", QuickRun.SafeFileName("II полугодие"), "период без изменений");
            Check.Equal("a b", QuickRun.SafeFileName("a:b"), "запрещённый символ заменён");

            string templateDir = Folder("quick-tpl");
            string template = MakeTemplate(templateDir);

            // 1. Two clean reports: summary written to a new file, nothing overwritten on the second run.
            string okIn = Folder("quick-in-ok");
            MakeReport(okIn, "Зона 1.docx", SyntheticForm.Constant("2"));
            MakeReport(okIn, "Зона 2.docx", SyntheticForm.Constant("5"));
            string okOut = Path.Combine(_root, "quick-out-ok");   // not created yet: must be created

            QuickRunRequest req = new QuickRunRequest();
            req.TemplatePath = template;
            req.InputFolder = okIn;
            req.OutputFolder = okOut;
            req.PeriodLabel = "II полугодие";

            QuickRunResult first = QuickRun.Run(req);
            Check.True(first.Built, "свод собран: " + ProblemsText(first));
            Check.Equal(0, first.Problems.Count, "блокировок нет");
            Check.True(File.Exists(first.OutputPath), "файл свода создан");
            Check.Equal(2, first.Sources.Count, "в своде два отчёта");
            Check.True(first.StatusLine.StartsWith("Готово: 2 отчёта", StringComparison.Ordinal), "строка статуса: " + first.StatusLine);

            string firstHash = Hashing.Sha256File(first.OutputPath);
            QuickRunResult second = QuickRun.Run(req);
            Check.True(second.Built, "второй запуск тоже собран");
            Check.True(second.OutputPath != first.OutputPath, "второй свод получил новое имя");
            Check.Equal(firstHash, Hashing.Sha256File(first.OutputPath), "первый свод не перезаписан");

            // 2. Template placed among the reports: blocked, source untouched.
            string tplIn = Folder("quick-in-tpl");
            File.Copy(template, Path.Combine(tplIn, "Зона 1.docx"));
            QuickRunRequest tplReq = new QuickRunRequest();
            tplReq.TemplatePath = template; tplReq.InputFolder = tplIn; tplReq.OutputFolder = okOut; tplReq.PeriodLabel = "p";
            QuickRunResult tplRes = QuickRun.Run(tplReq);
            Check.False(tplRes.Built, "бланк среди отчётов блокирует свод");
            Check.Contains(ProblemsText(tplRes), "пустой бланк", "сообщение о бланке");

            // 3. Same content under two names: blocked, no silent choice.
            string dupIn = Folder("quick-in-dup");
            string dupSrc = MakeReport(dupIn, "Зона 1.docx", SyntheticForm.Constant("3"));
            File.Copy(dupSrc, Path.Combine(dupIn, "Зона 2 копия.docx"));
            QuickRunRequest dupReq = new QuickRunRequest();
            dupReq.TemplatePath = template; dupReq.InputFolder = dupIn; dupReq.OutputFolder = okOut; dupReq.PeriodLabel = "p";
            QuickRunResult dupRes = QuickRun.Run(dupReq);
            Check.False(dupRes.Built, "одинаковое содержимое блокирует свод");
            Check.Contains(ProblemsText(dupRes), "одинаковое содержимое", "сообщение о дубле");

            // 4. One explicit zone, two different files: blocked.
            string zoneIn = Folder("quick-in-zone");
            MakeReport(zoneIn, "Зона 1.docx", SyntheticForm.Constant("2"));
            MakeReport(zoneIn, "зона_01 вариант.docx", SyntheticForm.Constant("7"));
            QuickRunRequest zoneReq = new QuickRunRequest();
            zoneReq.TemplatePath = template; zoneReq.InputFolder = zoneIn; zoneReq.OutputFolder = okOut; zoneReq.PeriodLabel = "p";
            QuickRunResult zoneRes = QuickRun.Run(zoneReq);
            Check.False(zoneRes.Built, "одна явная зона дважды блокирует свод");
            Check.Contains(ProblemsText(zoneRes), "зона 1", "сообщение о зоне");

            // 5. Legacy .doc among good reports: blocked with the file name and action.
            string docIn = Folder("quick-in-doc");
            MakeReport(docIn, "Зона 1.docx", SyntheticForm.Constant("2"));
            byte[] cfb = new byte[512];
            cfb[0] = 0xD0; cfb[1] = 0xCF; cfb[2] = 0x11; cfb[3] = 0xE0;
            cfb[4] = 0xA1; cfb[5] = 0xB1; cfb[6] = 0x1A; cfb[7] = 0xE1;
            File.WriteAllBytes(Path.Combine(docIn, "Зона 2.doc"), cfb);
            QuickRunRequest docReq = new QuickRunRequest();
            docReq.TemplatePath = template; docReq.InputFolder = docIn; docReq.OutputFolder = okOut; docReq.PeriodLabel = "p";
            QuickRunResult docRes = QuickRun.Run(docReq);
            Check.False(docRes.Built, ".doc блокирует свод");
            Check.Contains(ProblemsText(docRes), "Зона 2.doc", "имя файла .doc в списке");
            Check.Contains(ProblemsText(docRes), ".docx", "действие для .doc");

            // 6. A mistyped number (digits present, not a valid whole number): blocked, the value is shown.
            string cellIn = Folder("quick-in-cell");
            MakeReport(cellIn, "Зона 1.docx", SyntheticForm.Constant("7/"));
            QuickRunRequest cellReq = new QuickRunRequest();
            cellReq.TemplatePath = template; cellReq.InputFolder = cellIn; cellReq.OutputFolder = okOut; cellReq.PeriodLabel = "p";
            QuickRunResult cellRes = QuickRun.Run(cellReq);
            Check.False(cellRes.Built, "нечисловая ячейка блокирует свод");
            Check.Contains(ProblemsText(cellRes), "7/", "значение ячейки в списке");

            // 7. Missing blank and empty folder: explicit messages, no summary.
            QuickRunRequest noTpl = new QuickRunRequest();
            noTpl.TemplatePath = Path.Combine(templateDir, "нет-такого.docx"); noTpl.InputFolder = okIn; noTpl.OutputFolder = okOut; noTpl.PeriodLabel = "p";
            QuickRunResult noTplRes = QuickRun.Run(noTpl);
            Check.False(noTplRes.Built, "без бланка свода нет");
            Check.Contains(ProblemsText(noTplRes), "бланк не найден", "сообщение об отсутствии бланка");

            QuickRunRequest empty = new QuickRunRequest();
            empty.TemplatePath = template; empty.InputFolder = Folder("quick-in-empty"); empty.OutputFolder = okOut; empty.PeriodLabel = "p";
            QuickRunResult emptyRes = QuickRun.Run(empty);
            Check.False(emptyRes.Built, "пустая папка не даёт свода");
            Check.Contains(ProblemsText(emptyRes), "нет отчётов", "сообщение о пустой папке");
        }

        private static void TestPeriodsAndFolders()
        {
            // Two half-years only, named without a year.
            DateTime today = new DateTime(2026, 12, 29);
            Check.Equal("II полугодие", QuickRun.HalfYearLabel(today), "текущее полугодие — без года");
            Check.Equal("I полугодие", QuickRun.HalfYearLabel(new DateTime(2026, 6, 30)), "30 июня — I полугодие");
            Check.Equal("II полугодие", QuickRun.HalfYearLabel(new DateTime(2026, 7, 1)), "1 июля — II полугодие");

            List<string> presets = QuickRun.PeriodPresets();
            Check.Equal(2, presets.Count, "ровно два периода, списка годов нет");
            Check.Equal("I полугодие", presets[0], "первый — I полугодие");
            Check.Equal("II полугодие", presets[1], "второй — II полугодие");

            // A year in an old text or on the command line does not make another period.
            Check.Equal("II полугодие", QuickRun.HalfYearFromText("II полугодие 2026"), "год из текста отбрасывается");
            Check.Equal("I полугодие", QuickRun.HalfYearFromText(" i полугодие 2031 "), "регистр и пробелы");
            Check.True(QuickRun.HalfYearFromText("2026 год") == null, "год без полугодия — не период");
            Check.True(QuickRun.HalfYearFromText(string.Empty) == null, "пусто — не период");

            // The folder per half-year is remembered between launches; a cancelled pick (empty) changes nothing.
            string file = Path.Combine(Folder("period-folders"), "folders.ini");
            PeriodFolderStore first = new PeriodFolderStore(file);
            Check.True(first.Get("II полугодие") == null, "сначала папки не запомнены");
            Check.True(first.Set("II полугодие", @"D:\Отчёты\II"), "папка запомнена");
            Check.False(first.Set("I полугодие", string.Empty), "отмена (пустая папка) ничего не записывает");

            PeriodFolderStore second = new PeriodFolderStore(file);   // «перезапуск программы»
            Check.Equal(@"D:\Отчёты\II", second.Get("II полугодие"), "папка сохранена между запусками");
            Check.True(second.Get("I полугодие") == null, "другой период не затронут");

            Check.True(second.Set("I полугодие", @"E:\a=b"), "путь со знаком = сохраняется");
            PeriodFolderStore third = new PeriodFolderStore(file);
            Check.Equal(@"E:\a=b", third.Get("I полугодие"), "знак = в пути не ломает запись");
            Check.Equal(@"D:\Отчёты\II", third.Get("II полугодие"), "первый период на месте");

            Check.True(third.Remove("II полугодие"), "сброс к папке по умолчанию");
            PeriodFolderStore fourth = new PeriodFolderStore(file);
            Check.True(fourth.Get("II полугодие") == null, "после сброса — папка по умолчанию");
            Check.Equal(@"E:\a=b", fourth.Get("I полугодие"), "остальные периоды сохранены");

            // Default folders: separate per half-year, named without a year.
            string defI = QuickRun.DefaultInputFolder("I полугодие");
            string defII = QuickRun.DefaultInputFolder("II полугодие");
            Check.Contains(defI, Path.Combine("TOPR", "Отчёты"), "папка по умолчанию в TOPR\\Отчёты");
            Check.True(defI != defII, "у двух периодов разные папки по умолчанию");
            Check.True(defII.EndsWith("II полугодие", StringComparison.Ordinal), "папка названа по периоду без года");
            Check.False(defII.Contains("2026"), "в пути к папке нет года");

            // Settings written with a year in the key are read as the half-year: the newest year wins, a key without a year is kept.
            string legacyFile = Path.Combine(Folder("period-legacy"), "folders.ini");
            File.WriteAllText(legacyFile,
                "Folder.II полугодие 2025=D:\\old2025" + Environment.NewLine +
                "Folder.II полугодие 2026=D:\\old2026" + Environment.NewLine +
                "Folder.I полугодие 2026=E:\\oldI" + Environment.NewLine +
                "Folder.I полугодие=E:\\current" + Environment.NewLine, new UTF8Encoding(false));
            PeriodFolderStore legacy = new PeriodFolderStore(legacyFile);
            Check.Equal("D:\\old2026", legacy.Get("II полугодие"), "старый ключ с годом читается как полугодие; новее побеждает");
            Check.Equal("E:\\current", legacy.Get("I полугодие"), "ключ без года важнее старого с годом");
            Check.Equal("E:\\current", legacy.Get("I полугодие 2026"), "период с годом в тексте находит ту же папку");
        }

        private static void TestPairFormat()
        {
            long v;
            bool pair;

            // A/B: B counts, spaces around the slash are allowed.
            Check.True(TextNorm.TryParseReportValue("0/6", out v, out pair) && v == 6 && pair, "0/6 = 6");
            Check.True(TextNorm.TryParseReportValue("7/0", out v, out pair) && v == 0 && pair, "7/0 = 0");
            Check.True(TextNorm.TryParseReportValue("0 / 6", out v, out pair) && v == 6, "пробелы вокруг /");
            Check.True(TextNorm.TryParseReportValue("  3/  12 ", out v, out pair) && v == 12, "пробелы по краям и у /");
            Check.True(TextNorm.TryParseReportValue("12", out v, out pair) && v == 12 && !pair, "обычное число — не пара");

            // Not counted: incomplete pairs, dates, years, decimals, signs, extra separators, letters.
            string[] bad = new string[] { "7/", "/6", "/", "7/6/", "7//6", "01/6", "12.03.2026", "12/03", "2026/12", "12/2026",
                                          "1 000/2", "5,0/2", "-1/2", "1000/2", "a/6" };
            for (int i = 0; i < bad.Length; i++)
            {
                Check.False(TextNorm.TryParseReportValue(bad[i], out v, out pair), "«" + bad[i] + "» не считается");
            }

            // Through the reader: the summed value is B, the raw text is kept, and pairs are noted.
            string folder = Folder("pairs");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            ZoneReading six = ReportReader.Read(MakeReport(folder, "six.docx", SyntheticForm.Constant("0/6")), model, null);
            Check.True(six.Readable, "отчёт с парами прочитан");
            int pairs = 0;
            for (int i = 0; i < six.Cells.Count; i++)
            {
                CellReading c = six.Cells[i];
                if (c.Raw != "0/6") continue;
                pairs++;
                Check.True(c.State == ValueState.Number && c.Number == 6, "0/6 читается как 6: " + c.RowDisplay);
                Check.True(c.Note.Contains("A/B"), "пара отмечена в источниках");
            }
            Check.True(pairs > 0, "ячейки 0/6 найдены: " + pairs);

            ZoneReading zero = ReportReader.Read(MakeReport(folder, "zero.docx", SyntheticForm.Constant("7/0")), model, null);
            int zeros = 0;
            for (int i = 0; i < zero.Cells.Count; i++)
            {
                CellReading c = zero.Cells[i];
                if (c.Raw != "7/0") continue;
                zeros++;
                Check.True(c.State == ValueState.Zero && c.Number == 0, "7/0 читается как явный 0: " + c.RowDisplay);
            }
            Check.True(zeros > 0, "ячейки 7/0 найдены: " + zeros);
        }

        private static void TestRoundTrip()
        {
            string folder = Folder("roundtrip");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            string a = MakeReport(folder, "zone-a.docx", SyntheticForm.Constant("2"));
            string b = MakeReport(folder, "zone-b.docx", SyntheticForm.Constant("5"));
            ZoneReading ra = ReportReader.Read(a, model, null);
            ZoneReading rb = ReportReader.Read(b, model, null);

            List<AcceptedZone> zones = new List<AcceptedZone>();
            zones.Add(Accept("01", "v1", ra));
            zones.Add(Accept("02", "v1", rb));
            PilotSummary summary = SummaryEngine.Build(model, zones, "2025-Q4");

            string templateHashBefore = Hashing.Sha256File(templatePath);
            string outPath = Path.Combine(Folder("roundtrip-out"), "summary.docx");
            ExportResult export = DocxExporter.ExportSummary(templatePath, summary, outPath);
            Check.True(export.Ok, "экспорт выполнен: " + export.Error);
            Check.True(export.Written > 0, "записано значений: " + export.Written);
            Check.True(File.Exists(outPath), "итоговый файл создан");
            Check.Equal(templateHashBefore, Hashing.Sha256File(templatePath), "шаблон не изменён");

            // Re-read the exported document through the very same reader.
            ZoneReading back = ReportReader.Read(outPath, model, null);
            Check.True(back.Readable, "итоговый DOCX читается обратно");

            int compared = 0;
            for (int i = 0; i < summary.Fields.Count; i++)
            {
                FieldAggregate f = summary.Fields[i];
                if (!f.HasSum) continue;
                CellReading r = back.FindReading(f.FieldKey);
                Check.True(r != null, "обратное чтение: позиция найдена " + f.FieldKey);
                if (r == null) continue;
                Check.True(r.Countable, "обратное чтение: значение числовое " + f.FieldKey);
                Check.Equal(f.Sum, r.Number, "обратное чтение совпало: " + f.FieldKey);
                compared++;
            }
            Check.Equal(SyntheticForm.ValuePositionsExpected, compared, "сверены все счётные позиции");

            // Positions without data must stay untouched in the output (no invented zeros).
            Check.Equal(0, back.CountOf(ValueState.InvalidText), "в итоговом файле нет нечисловых данных");
        }

        // ---------------------------------------------------------------- 9
        private static void TestExportNeverOverwrites()
        {
            string folder = Folder("overwrite");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);
            string a = MakeReport(folder, "zone-a.docx", SyntheticForm.Constant("1"));
            ZoneReading ra = ReportReader.Read(a, model, null);

            List<AcceptedZone> zones = new List<AcceptedZone>();
            zones.Add(Accept("01", "v1", ra));
            PilotSummary summary = SummaryEngine.Build(model, zones, "2025-Q4");

            string templateHashBefore = Hashing.Sha256File(templatePath);
            ExportResult toTemplate = DocxExporter.ExportSummary(templatePath, summary, templatePath);
            Check.False(toTemplate.Ok, "экспорт поверх шаблона запрещён");

            string reportHashBefore = Hashing.Sha256File(a);
            List<string> sources = new List<string>();
            sources.Add(a);
            ExportResult toReport = DocxExporter.ExportSummary(templatePath, summary, a, sources);
            Check.False(toReport.Ok, "экспорт поверх отчёта запрещён");
            Check.Equal(reportHashBefore, Hashing.Sha256File(a), "отчёт не пострадал");

            string outPath = Path.Combine(Folder("overwrite-out"), "summary.docx");
            ExportResult ok = DocxExporter.ExportSummary(templatePath, summary, outPath);
            Check.True(ok.Ok, "экспорт в новый файл разрешён: " + ok.Error);
            Check.Equal(templateHashBefore, Hashing.Sha256File(templatePath), "шаблон после экспорта не изменён");
        }

        // ---------------------------------------------------------------- 10
        private static void TestDuplicatesAndEditions()
        {
            string folder = Folder("dups");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            string a = MakeReport(folder, "zone-a.docx", SyntheticForm.Constant("2"));
            string copyOfA = Path.Combine(folder, "zone-a-copy.docx");
            File.Copy(a, copyOfA);
            string b = MakeReport(folder, "zone-b.docx", SyntheticForm.Constant("3"));

            // The folder scan lists every .docx exactly once (a "*.doc" search pattern also matches
            // ".docx" on Windows) and skips foreign files and Word lock files.
            string scanDir = Path.Combine(_root, "dups-scan");
            if (Directory.Exists(scanDir)) Directory.Delete(scanDir, true);
            Directory.CreateDirectory(scanDir);
            foreach (string report in new string[] { a, copyOfA, b })
            {
                File.Copy(report, Path.Combine(scanDir, Path.GetFileName(report)), true);
            }
            File.WriteAllText(Path.Combine(scanDir, "notes.txt"), "не отчёт");
            File.WriteAllText(Path.Combine(scanDir, "~$zone-a.docx"), "lock");
            ReportSet scanned = new ReportSet();
            scanned.Scan(scanDir, model, null);
            Check.Equal(3, scanned.Slots.Count, "скан: три .docx, каждый ровно один раз");

            ZoneReading ra = ReportReader.Read(a, model, null);
            ZoneReading rb = ReportReader.Read(b, model, null);
            ZoneReading rc = ReportReader.Read(copyOfA, model, null);

            ReportSet set = new ReportSet();

            ZoneSlot sa = new ZoneSlot();
            sa.FilePath = a; sa.FileName = "zone-a.docx"; sa.Sha256 = Hashing.Sha256File(a);
            sa.Reading = ra; sa.Zone = "01"; sa.Version = "v1"; sa.Accepted = true;
            ReportSet.Describe(sa);
            set.Slots.Add(sa);

            ZoneSlot sc = new ZoneSlot();
            sc.FilePath = copyOfA; sc.FileName = "zone-a-copy.docx"; sc.Sha256 = Hashing.Sha256File(copyOfA);
            sc.Reading = rc; sc.Zone = "02"; sc.Version = "v1"; sc.Accepted = true;
            ReportSet.Describe(sc);
            set.Slots.Add(sc);

            ZoneSlot sb = new ZoneSlot();
            sb.FilePath = b; sb.FileName = "zone-b.docx"; sb.Sha256 = Hashing.Sha256File(b);
            sb.Reading = rb; sb.Zone = "01"; sb.Version = "v2"; sb.Accepted = false;
            ReportSet.Describe(sb);
            set.Slots.Add(sb);

            ValidationResult v1 = set.Validate();
            bool hiddenDup = false;
            bool twoEditions = false;
            for (int i = 0; i < v1.Issues.Count; i++)
            {
                if (v1.Issues[i].Code == "hidden-duplicate-accepted") hiddenDup = true;
                if (v1.Issues[i].Code == "zone-two-editions") twoEditions = true;
            }
            Check.True(hiddenDup, "скрытый повтор, принятый как две зоны, — ошибка");
            Check.False(v1.CanBuild, "свод блокируется до разрешения повтора");
            Check.True(twoEditions, "две редакции одной зоны отмечены");

            // Operator resolves: one copy is a duplicate, the other zone keeps its own file.
            sc.Accepted = false;
            ValidationResult v2 = set.Validate();
            Check.Equal(0, v2.Issues.CountOf(Severity.Error), "после снятия повтора ошибок нет");
            Check.True(v2.CanBuild, "свод можно строить");
            Check.Equal(1, v2.Accepted.Count, "принята одна зона");

            // Now accept the second edition of zone 01 as well -> conflict must block.
            sb.Accepted = true;
            ValidationResult v3 = set.Validate();
            bool conflict = false;
            for (int i = 0; i < v3.Issues.Count; i++) if (v3.Issues[i].Code == "zone-conflict") conflict = true;
            Check.True(conflict, "две принятые редакции одной зоны — конфликт");
            Check.False(v3.CanBuild, "свод заблокирован до выбора одной редакции");
        }

        // ---------------------------------------------------------------- 11
        private static void TestCorruptDocuments()
        {
            string folder = Folder("corrupt");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            string garbage = Path.Combine(folder, "garbage.docx");
            File.WriteAllBytes(garbage, new byte[] { 0x00, 0x01, 0x02, 0x03, 0x04, 0x05, 0x06, 0x07, 0x08 });

            byte[] templateBytes = File.ReadAllBytes(templatePath);
            string truncated = Path.Combine(folder, "truncated.docx");
            File.WriteAllBytes(truncated, Sub(templateBytes, templateBytes.Length / 3));

            string empty = Path.Combine(folder, "empty.docx");
            File.WriteAllBytes(empty, new byte[0]);

            string[] paths = new string[] { garbage, truncated, empty };
            for (int i = 0; i < paths.Length; i++)
            {
                string p = paths[i];
                Check.NoThrow("проба формата не падает: " + Path.GetFileName(p), delegate
                {
                    FormatProbeResult probe = FormatProbe.Probe(p);
                    Check.False(probe.IsWordprocessing, Path.GetFileName(p) + ": не считается DOCX");
                });

                ZoneReading reading = ReportReader.Read(p, model, null);
                Check.False(reading.Readable, Path.GetFileName(p) + ": не читается");
                Check.True(reading.Issues.Count > 0, Path.GetFileName(p) + ": причина указана");
            }

            Check.NoThrow("шаблон из мусора не падает", delegate
            {
                TemplateModel bad = TemplateExtractor.Extract(garbage);
                Check.False(bad.IsValid, "мусор не признан шаблоном");
            });
        }

        private static byte[] Sub(byte[] source, int length)
        {
            byte[] result = new byte[length];
            Array.Copy(source, result, length);
            return result;
        }

        // ---------------------------------------------------------------- 12
        private static void TestXxeRefused()
        {
            string folder = Folder("xxe");
            string secret = Path.Combine(folder, "secret.txt");
            File.WriteAllText(secret, "SECRET-CONTENT-MUST-NOT-APPEAR");

            string documentXml =
                "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                "<!DOCTYPE w:document [ <!ENTITY xxe SYSTEM \"file:///" + secret.Replace("\\", "/") + "\"> ]>" +
                "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                "<w:body><w:p><w:r><w:t>&xxe;</w:t></w:r></w:p></w:body></w:document>";

            string path = Path.Combine(folder, "xxe.docx");
            WriteRawDocx(path, documentXml);

            string error;
            System.Xml.Linq.XDocument doc = DocxIO.LoadDocument(path, out error);
            Check.True(doc == null, "документ с DTD не загружается");
            Check.True(error != null && error.Length > 0, "причина отказа указана: " + error);

            TemplateModel model = TemplateExtractor.Extract(path);
            Check.False(model.IsValid, "документ с DTD не признан шаблоном");

            ZoneReading reading = ReportReader.Read(path, model, null);
            Check.False(reading.Readable, "документ с DTD не читается как отчёт");
            bool leaked = false;
            if (error != null && error.IndexOf("SECRET", StringComparison.Ordinal) >= 0) leaked = true;
            Check.False(leaked, "содержимое внешней сущности не попалo в сообщения");
        }

        private static void WriteRawDocx(string path, string documentXml)
        {
            using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                AddEntry(zip, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                    "</Types>");
                AddEntry(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
                    "</Relationships>");
                AddEntry(zip, "word/document.xml", documentXml);
            }
        }

        private static void AddEntry(ZipArchive zip, string name, string content)
        {
            ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.Optimal);
            using (Stream s = entry.Open())
            {
                byte[] bytes = new UTF8Encoding(false).GetBytes(content);
                s.Write(bytes, 0, bytes.Length);
            }
        }

        // ---------------------------------------------------------------- 13
        private static void TestLegacyDoc()
        {
            string folder = Folder("legacy");
            string path = Path.Combine(folder, "old.doc");
            byte[] cfb = new byte[512];
            cfb[0] = 0xD0; cfb[1] = 0xCF; cfb[2] = 0x11; cfb[3] = 0xE0;
            cfb[4] = 0xA1; cfb[5] = 0xB1; cfb[6] = 0x1A; cfb[7] = 0xE1;
            File.WriteAllBytes(path, cfb);

            FormatProbeResult probe = FormatProbe.Probe(path);
            Check.True(probe.Kind == FormatKind.LegacyDoc, "настоящий .doc опознан по содержимому");
            Check.False(probe.IsWordprocessing, "поддержка .doc не имитируется");
            Check.Contains(probe.Advice, ".docx", "подсказка про пересохранение в .docx");

            string rtf = Path.Combine(folder, "fake.doc");
            File.WriteAllText(rtf, "{\\rtf1\\ansi test}");
            Check.True(FormatProbe.Probe(rtf).Kind == FormatKind.Rtf, "RTF под видом .doc опознан");

            string templateFolder = Folder("legacy-tpl");
            string templatePath = MakeTemplate(templateFolder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);
            ZoneReading reading = ReportReader.Read(path, model, null);
            Check.False(reading.Readable, ".doc не читается как отчёт");
            Check.True(reading.Issues.Count > 0, "причина и совет показаны пользователю");
        }

        // ---------------------------------------------------------------- 14
        private static void TestStrictNumbers()
        {
            long value;
            Check.True(TextNorm.TryParseCount("0", out value) && value == 0, "0 — число");
            Check.True(TextNorm.TryParseCount(" 12 ", out value) && value == 12, "пробелы вокруг допустимы");
            Check.True(TextNorm.TryParseCount("007", out value) && value == 7, "ведущие нули допустимы");
            Check.True(TextNorm.TryParseCount("123456789", out value), "9 цифр допустимы");

            string[] bad = new string[] { "-1", "+5", "5,0", "5.0", "1 000", "1'000", "abc", "5 чел", "", "1234567890", "٣" };
            for (int i = 0; i < bad.Length; i++)
            {
                Check.False(TextNorm.TryParseCount(bad[i], out value), "«" + bad[i] + "» — не число для пилота");
            }
        }

        // ---------------------------------------------------------------- 15
        private static void TestThemesCarried()
        {
            string folder = Folder("themes");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);
            Check.Equal(1, model.ThemesTable.HeaderRowCount, "раздел 3.2 бланка: одна строка заголовка");

            string report = MakeReport(folder, "zone.docx", SyntheticForm.Constant("1"));
            ZoneReading reading = ReportReader.Read(report, model, null);
            // Fixture: ТЕМА 1 (one «+»), ТЕМА 2 (two «+»), one empty row that must not be carried.
            Check.Equal(2, reading.Themes.Count, "две непустые темы перенесены; пустая строка не переносится");
            Check.Equal("ТЕМА 1", reading.Themes[0].Title, "первая тема");
            Check.Equal(1, reading.Themes[0].Categories.Count, "у первой темы одна категория");
            Check.Equal("ИНФОРМ. ПИСЬМО", reading.Themes[0].Categories[0], "категория первой темы");
            Check.Equal(2, reading.Themes[1].Categories.Count, "у второй темы две категории: «+» в двух графах");
            Check.False(AnyError(reading), "обычный раздел 3.2 без ошибок");

            List<AcceptedZone> zones = new List<AcceptedZone>();
            zones.Add(Accept("01", "v1", reading));
            PilotSummary summary = SummaryEngine.Build(model, zones, "2025-Q4");
            Check.Equal(2, summary.Themes.Count, "в своде две строки тем");

            int themeFields = 0;
            for (int i = 0; i < summary.Fields.Count; i++)
            {
                if (summary.Fields[i].TableKey == "T6") themeFields++;
            }
            Check.Equal(0, themeFields, "раздел 3.2 не попадает в числовые позиции свода");
            Check.Equal(SyntheticForm.ValuePositionsExpected, summary.SummablePositions, "состав счётных позиций не изменился");

            bool noted = false;
            for (int i = 0; i < reading.Notes.Count; i++)
            {
                if (reading.Notes[i].IndexOf("3.2", StringComparison.Ordinal) >= 0) noted = true;
            }
            Check.True(noted, "в пометках отчёта сказано про раздел 3.2");
        }

        // ---------------------------------------------------------------- 39
        private static void TestThemesMultiMark()
        {
            string folder = Folder("themes-marks");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            string[] headers = { "НАЗВАНИЕ ТЕМЫ", "ИНФОРМ. ПИСЬМО", "ОБЗОР", "МЕТОД. РЕКОМЕНДАЦИИ" };
            string[][] rows = {
                new string[] { "ТЕМА А", "+", "+", "+" },
                new string[] { "ТЕМА Б", "+ +", "", "" },
                new string[] { "ТЕМА В", "", "v", "" }
            };
            string report = MakeReportWithThemes(folder, "marks.docx", headers, rows);
            ZoneReading reading = ReportReader.Read(report, model, null);

            Check.Equal(1, reading.Themes.Count, "переносится только тема без неизвестных отметок");
            Check.Equal("ТЕМА А", reading.Themes[0].Title, "тема с тремя «+» перенесена");
            Check.Equal(3, reading.Themes[0].Categories.Count, "три «+» в одной строке дают три категории");
            Check.True(HasError(reading, "themes-unknown-mark"), "«+ +» и «v» диагностированы как неизвестные знаки");
            Check.True(HasMessage(reading, "themes-unknown-mark", "строка 3 таблицы тем"), "ошибка указывает строку 3 (ТЕМА Б)");
            Check.True(HasMessage(reading, "themes-unknown-mark", "строка 4 таблицы тем"), "ошибка указывает строку 4 (ТЕМА В)");
        }

        // ---------------------------------------------------------------- 40
        private static void TestThemesReordered()
        {
            string folder = Folder("themes-order");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            // Columns in a different order: the reader must attach marks by heading, not by position.
            string[] headers = { "НАЗВАНИЕ ТЕМЫ", "ОБЗОР", "МЕТОД. РЕКОМЕНДАЦИИ", "ИНФОРМ. ПИСЬМО" };
            string[][] rows = {
                new string[] { "ТЕМА 2", "", "+", "+" },
                new string[] { "ТЕМА 1", "+", "", "" }
            };
            string report = MakeReportWithThemes(folder, "order.docx", headers, rows);
            ZoneReading reading = ReportReader.Read(report, model, null);

            Check.False(AnyError(reading), "перестановка граф не даёт ошибок");
            Check.Equal(2, reading.Themes.Count, "две темы");
            Check.Equal("ТЕМА 2", reading.Themes[0].Title, "порядок строк отчёта сохранён: сначала ТЕМА 2");
            Check.True(Has(reading.Themes[0].Categories, "МЕТОД. РЕКОМЕНДАЦИИ"), "ТЕМА 2: МЕТОД. РЕКОМЕНДАЦИИ по заголовку");
            Check.True(Has(reading.Themes[0].Categories, "ИНФОРМ. ПИСЬМО"), "ТЕМА 2: ИНФОРМ. ПИСЬМО по заголовку");
            Check.False(Has(reading.Themes[0].Categories, "ОБЗОР"), "ТЕМА 2 не получает ОБЗОР");
            Check.Equal("ТЕМА 1", reading.Themes[1].Title, "вторая тема");
            Check.Equal(1, reading.Themes[1].Categories.Count, "ТЕМА 1: одна категория");
            Check.Equal("ОБЗОР", reading.Themes[1].Categories[0], "ТЕМА 1: ОБЗОР по заголовку");
        }

        // ---------------------------------------------------------------- 41
        private static void TestThemesMissingColumn()
        {
            string folder = Folder("themes-missing-col");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            // A) The МЕТОД. РЕКОМЕНДАЦИИ heading is absent: known categories are carried, nothing is guessed.
            string[] headersA = { "НАЗВАНИЕ ТЕМЫ", "ИНФОРМ. ПИСЬМО", "ОБЗОР" };
            string[][] rowsA = { new string[] { "ТЕМА 1", "+", "+" } };
            ZoneReading readingA = ReportReader.Read(MakeReportWithThemes(folder, "missing.docx", headersA, rowsA), model, null);
            Check.False(AnyError(readingA), "отсутствующая графа не блокирует известные");
            Check.True(HasError(readingA, "themes-column-missing") == false, "отсутствующая графа — предупреждение, не ошибка");
            Check.True(HasWarning(readingA, "themes-column-missing"), "отсутствующая графа названа предупреждением");
            Check.Equal(2, readingA.Themes[0].Categories.Count, "известные категории перенесены");

            // B) An unnamed column holds a «+»: its category is unknown, so the row is not carried.
            string[] headersB = { "НАЗВАНИЕ ТЕМЫ", "ИНФОРМ. ПИСЬМО", "", "ОБЗОР" };
            string[][] rowsB = { new string[] { "ТЕМА 1", "", "+", "+" } };
            ZoneReading readingB = ReportReader.Read(MakeReportWithThemes(folder, "unnamed.docx", headersB, rowsB), model, null);
            Check.True(HasError(readingB, "themes-unknown-column"), "«+» под безымянной графой — ошибка");
            Check.True(HasMessage(readingB, "themes-unknown-column", "строка 2 таблицы тем"), "ошибка указывает строку");
            Check.Equal(0, readingB.Themes.Count, "тема с неясной категорией не переносится");
        }

        // ---------------------------------------------------------------- 42
        private static void TestThemesExportRows()
        {
            string folder = Folder("themes-export");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            List<AcceptedZone> zones = new List<AcceptedZone>();
            string[] names = { "z1.docx", "z2.docx", "z3.docx" };
            for (int i = 0; i < names.Length; i++)
            {
                string report = MakeReport(folder, names[i], SyntheticForm.Constant("1"));
                zones.Add(Accept("0" + (i + 1), "v1", ReportReader.Read(report, model, null)));
            }

            PilotSummary summary = SummaryEngine.Build(model, zones, "2025-Q4");
            Check.Equal(6, summary.Themes.Count, "три источника по две темы: шесть строк, без дедупликации");

            string outPath = Path.Combine(folder, "itog.docx");
            ExportResult result = DocxExporter.ExportSummary(templatePath, summary, outPath);
            Check.True(result.Ok, "экспорт с шестью строками тем: " + result.Error);
            Check.Equal(6, result.ThemeRows, "строк тем записано");

            string error;
            XDocument document = DocxIO.LoadDocument(outPath, out error);
            Check.True(document != null, "итоговый файл открывается: " + error);
            List<GridTable> tables = GridTable.ReadBodyTables(document, out error);
            Check.True(tables != null, "таблицы итога читаются: " + error);
            Check.Equal(6, tables.Count, "все шесть таблиц на месте");

            GridTable themes = tables[5];
            Check.Equal(7, themes.Rows.Count, "шапка и шесть строк тем");
            Check.Equal("НАЗВАНИЕ ТЕМЫ", themes.Rows[0].Cells[0].Text, "шапка не изменилась");
            Check.True(themes.Rows[1].Cells[0].Text.EndsWith("ТЕМА 1", StringComparison.Ordinal), "первая строка: ТЕМА 1 (перед ней красный источник)");
            Check.Equal("+", themes.Rows[1].Cells[1].Text, "ТЕМА 1 отмечена в ИНФОРМ. ПИСЬМО");
            Check.True(themes.Rows[2].Cells[0].Text.EndsWith("ТЕМА 2", StringComparison.Ordinal), "вторая строка: ТЕМА 2");
            Check.Equal("+", themes.Rows[2].Cells[2].Text, "ТЕМА 2 отмечена в ОБЗОР");
            Check.Equal("+", themes.Rows[2].Cells[3].Text, "ТЕМА 2 отмечена в МЕТОД. РЕКОМЕНДАЦИИ");
            Check.True(themes.Rows[6].Cells[0].Text.EndsWith("ТЕМА 2", StringComparison.Ordinal), "последняя строка (третий источник) записана");
        }

        // ---------------------------------------------------------------- 45
        private static void TestThemeSourcePrefixRed()
        {
            // Synthetic names only. A recognised person is taken from the file name, an unrecognised file is named as the source.
            Check.Equal("Тестов Т.Т.", ThemeSource.For("Тестов Т.Т. Зона 1.docx", ""), "инициалы из имени файла");
            Check.Equal("Тестов Тест Тестович", ThemeSource.For("Тестов Тест Тестович.docx", ""), "полное ФИО из имени файла");
            Check.Equal("[источник: Зона 1]", ThemeSource.For("Зона 1.docx", ""), "нет ФИО — имя файла как источник");
            Check.Equal("[источник: Тестов Т.Т. Иванов И.И.]", ThemeSource.For("Тестов Т.Т. Иванов И.И..docx", ""), "два кандидата — не угадываем");

            string folder = Folder("theme-prefix");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            string[] headers = { "НАЗВАНИЕ ТЕМЫ", "ИНФОРМ. ПИСЬМО", "ОБЗОР", "МЕТОД. РЕКОМЕНДАЦИИ" };
            string[][] firstRows = {
                new string[] { "ТЕМА 1", "+", "", "" },
                new string[] { "ТЕМА 2", "", "+", "+" }
            };
            string[][] secondRows = { new string[] { "ТЕМА 3", "", "", "+" } };
            List<AcceptedZone> zones = new List<AcceptedZone>();
            string named = MakeReportWithThemes(folder, "Тестов Т.Т. Зона 1.docx", headers, firstRows);
            string plain = MakeReportWithThemes(folder, "Зона 2.docx", headers, secondRows);
            zones.Add(Accept("01", "v1", ReportReader.Read(named, model, null)));
            zones.Add(Accept("02", "v1", ReportReader.Read(plain, model, null)));

            PilotSummary summary = SummaryEngine.Build(model, zones, "II полугодие");
            Check.Equal(3, summary.Themes.Count, "три темы из двух отчётов, без дедупликации");

            string outPath = Path.Combine(folder, "prefix.docx");
            ExportResult result = DocxExporter.ExportSummary(templatePath, summary, outPath);
            Check.True(result.Ok, "экспорт с префиксами: " + result.Error);

            string error;
            XDocument document = DocxIO.LoadDocument(outPath, out error);
            Check.True(document != null, "итог открывается: " + error);
            if (document == null) return;

            // Every theme gets its own «ФИО: » run; the label runs are red; the title runs are not.
            int fioRuns = 0;
            int redLabels = 0;
            int redTitles = 0;
            foreach (XElement run in document.Descendants(DocxIO.W + "r"))
            {
                string text = RunText(run);
                bool red = IsRed(run);
                if (text == "ФИО: ")
                {
                    fioRuns++;
                    Check.True(red, "«ФИО: » красный");
                }
                else if (text == "Тестов Т.Т. " || text == "[источник: Зона 2] ")
                {
                    if (red) redLabels++;
                }
                else if (text == "ТЕМА 1" || text == "ТЕМА 2" || text == "ТЕМА 3")
                {
                    if (red) redTitles++;
                }
            }
            Check.Equal(3, fioRuns, "у каждой темы отдельный run «ФИО: »");
            Check.Equal(3, redLabels, "метка источника красная у каждой темы (ФИО или имя файла)");
            Check.Equal(0, redTitles, "текст темы не окрашен в красный");

            // The label of a recognised person sits in front of the title in the same cell.
            Check.True(CellTextOf(document, "ТЕМА 1").StartsWith("ФИО: Тестов Т.Т. ТЕМА 1", StringComparison.Ordinal), "ФИО перед темой в той же ячейке");
            Check.True(CellTextOf(document, "ТЕМА 3").StartsWith("ФИО: [источник: Зона 2] ТЕМА 3", StringComparison.Ordinal), "неизвестное ФИО — имя файла перед темой");

            // The mark columns are untouched: «+» stays in its own cell.
            GridTable themes = GridTable.ReadBodyTables(document, out error)[5];
            Check.Equal("+", themes.Rows[1].Cells[1].Text, "ТЕМА 1 — «+» в ИНФОРМ. ПИСЬМО как раньше");
            Check.Equal("+", themes.Rows[2].Cells[3].Text, "ТЕМА 2 — «+» в МЕТОД. РЕКОМЕНДАЦИИ как раньше");

            // Removing the prefix runs leaves the theme exactly as before.
            Check.True(CellTextOf(document, "ТЕМА 2").EndsWith("ТЕМА 2", StringComparison.Ordinal), "тема без префикса совпадает");
        }

        private static string RunText(XElement run)
        {
            StringBuilder sb = new StringBuilder();
            foreach (XElement t in run.Elements(DocxIO.W + "t")) sb.Append(t.Value);
            return sb.ToString();
        }

        private static bool IsRed(XElement run)
        {
            XElement props = run.Element(DocxIO.W + "rPr");
            if (props == null) return false;
            XElement color = props.Element(DocxIO.W + "color");
            return color != null && string.Equals(color.Attribute(DocxIO.W + "val") == null ? string.Empty : color.Attribute(DocxIO.W + "val").Value, "FF0000", StringComparison.OrdinalIgnoreCase);
        }

        // The text of the table cell whose own title run equals the given title.
        private static string CellTextOf(XDocument document, string title)
        {
            foreach (XElement cell in document.Descendants(DocxIO.W + "tc"))
            {
                bool hasTitle = false;
                foreach (XElement run in cell.Descendants(DocxIO.W + "r"))
                {
                    if (RunText(run) == title) hasTitle = true;
                }
                if (!hasTitle) continue;
                StringBuilder sb = new StringBuilder();
                foreach (XElement run in cell.Descendants(DocxIO.W + "r")) sb.Append(RunText(run));
                return sb.ToString();
            }
            return string.Empty;
        }

        // ---------------------------------------------------------------- 46
        private static void TestNoTestLineInWordCopy()
        {
            string folder = Folder("no-word-marker");
            string inDir = Folder("no-word-marker-in");
            string template = MakeTemplate(folder);
            MakeReport(inDir, "Зона 1.docx", SyntheticForm.Constant("2"));

            QuickRunRequest request = new QuickRunRequest();
            request.TemplatePath = template;
            request.InputFolder = inDir;
            request.OutputFolder = Folder("no-word-marker-out");
            request.PeriodLabel = "I полугодие";
            QuickRunResult res = QuickRun.Run(request);
            Check.True(res.Built, "полный свод собран: " + ProblemsText(res));
            if (!res.Built) return;

            // The Word copy carries no service paragraph.
            string error;
            XDocument document = DocxIO.LoadDocument(res.OutputPath, out error);
            Check.True(document != null, "итог открывается: " + error);
            if (document == null) return;
            foreach (XElement t in document.Descendants(DocxIO.W + "t"))
            {
                Check.False(t.Value.Contains("ТЕСТОВЫЙ СВОД"), "в Word нет служебной надписи о тестовом своде");
                Check.False(t.Value.Contains("(пилот"), "в Word нет пилотной надписи");
            }

            // The protocol keeps the marker and the diagnostics.
            Check.True(res.ProtocolPath.Length > 0 && File.Exists(res.ProtocolPath), "протокол записан даже для полного свода");
            if (res.ProtocolPath.Length == 0 || !File.Exists(res.ProtocolPath)) return;
            string protocol = File.ReadAllText(res.ProtocolPath, Encoding.UTF8);
            Check.Contains(protocol, "MARKER;", "маркер в протоколе");
            Check.Contains(protocol, "ТЕСТОВЫЙ СВОД", "тестовый режим указан в протоколе");
            Check.Contains(protocol, "SUMMARY;", "сведения свода в протоколе");
        }

        // ---------------------------------------------------------------- 47
        private static void TestThemeSourceFromHeader()
        {
            // Synthetic names only. A generic file name takes the person from the signed header line.
            Check.Equal("Тестова Т.Т.", ThemeSource.For("Отчёт.docx", "Тестова Т.Т."), "общее имя файла — ФИО из шапки");
            Check.Equal("Тестов Т.Т.", ThemeSource.For("Тестов Т.Т. Зона 1.docx", "Тестов Т.Т."), "одинаковое ФИО — имя файла");
            Check.Equal("Тестов Тест Тестович", ThemeSource.For("Тестов Тест Тестович.docx", "Тестов Т.Т."), "полное ФИО из файла при той же фамилии и инициале");
            Check.True(ThemeSource.For("Тестов Т.Т. Зона 1.docx", "Иванов И.И.").Contains("не совпадают"), "расхождение помечено, не решено молча");
            // Typical case difference of a surname in one pair: the file form wins when the pair is confirmed.
            Check.Equal("Тестов А.А.", ThemeSource.For("Тестов А.А. Зона 1.docx", "Тестова А.А."), "падеж фамилии: пара подтверждена, приоритет у имени файла");
            Check.Equal("Тестов А.Б.", ThemeSource.For("Тестов А.Б. Зона 1.docx", "Тестова А.Б."), "падеж фамилии при двух совпавших инициалах");
            // Strict initials: a different first or second initial is a conflict, and both forms are kept.
            Check.True(ThemeSource.For("Тестов А.А. Зона 1.docx", "Тестова Б.А.").Contains("не совпадают"), "другой первый инициал — конфликт");
            Check.True(ThemeSource.For("Тестов А.Б. Зона 1.docx", "Тестова А.В.").Contains("не совпадают"), "другой второй инициал — конфликт");
            Check.True(ThemeSource.For("Иванов А.А. Зона 1.docx", "Тестова А.А.").Contains("не совпадают"), "другая фамилия — конфликт");
            // Surname on «-ян» (synthetic): nominative in the file name, genitive in the header — the same pair.
            Check.Equal("Тестян А.А.", ThemeSource.For("Тестян А.А. Зона 1.docx", "Тестяна А.А."), "фамилия на «-ян»: пара подтверждена, приоритет у имени файла");
            Check.True(ThemeSource.For("Тестян А.А. Зона 1.docx", "Тестяна Б.А.").Contains("не совпадают"), "фамилия на «-ян»: другой инициал — конфликт");
            Check.Equal("[источник: Отчёт]", ThemeSource.For("Отчёт.docx", ""), "нет ни имени, ни подписи — файл как источник");

            // The header reader: one signed line gives the person; no line or two people give nothing.
            Check.Equal("Тестова Т.Т.", ThemeSource.HeaderSigner(HeaderDocument("Сведения о результатах работы за декабрь, капитана юстиции Тестова Т.Т. за 2026 год")), "подпись в шапке распознана");
            Check.Equal(string.Empty, ThemeSource.HeaderSigner(HeaderDocument("Служебная строка без подписи")), "без строки — пусто");
            Check.Equal(string.Empty, ThemeSource.HeaderSigner(HeaderDocument("Сведения о результатах работы: капитана юстиции Тестова Т.Т. и капитана юстиции Иванова И.И.")), "два человека — пусто");

            // The signed line inside the first (service) table is read; the same line in the second table is not.
            string signed = "Сведения о результатах работы за декабрь 2026 года, капитана юстиции Тестова Т.Т.";
            Check.Equal("Тестова Т.Т.", ThemeSource.HeaderSigner(ServiceTableDoc(signed, "Служебная строка")), "подпись внутри первой служебной таблицы распознана");
            Check.Equal(string.Empty, ThemeSource.HeaderSigner(ServiceTableDoc("Служебная строка", signed)), "подпись во второй таблице не читается");
            Check.Equal(string.Empty, ThemeSource.HeaderSigner(ServiceTableDoc(signed + " и капитана юстиции Иванова И.И.", "")), "два человека в первой таблице — пусто");

            // End to end: the signed line sits in the header, before the first table; the file name is generic.
            string folder = Folder("theme-header");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);
            string[] headers = { "НАЗВАНИЕ ТЕМЫ", "ИНФОРМ. ПИСЬМО", "ОБЗОР", "МЕТОД. РЕКОМЕНДАЦИИ" };
            string report = MakeReportWithThemes(folder, "Отчёт.docx", headers, new string[][] { new string[] { "ТЕМА 1", "+", "", "" } });

            string error;
            XDocument document = DocxIO.LoadDocument(report, out error);
            Check.True(document != null, "отчёт открывается: " + error);
            if (document == null) return;
            XElement body = document.Root.Element(DocxIO.W + "body");
            XElement firstTable = body.Element(DocxIO.W + "tbl");
            // The signed line sits inside the first (service) table, as in the real reports.
            XElement signerParagraph = new XElement(DocxIO.W + "p", new XElement(DocxIO.W + "r", new XElement(DocxIO.W + "t",
                "Сведения о результатах работы за декабрь 2026 года, капитана юстиции Тестова Т.Т.")));
            foreach (XElement cell in firstTable.Descendants(DocxIO.W + "tc"))
            {
                cell.Add(signerParagraph);
                break;
            }
            string withHeader = Path.Combine(folder, "Отчёт с шапкой.docx");
            Check.True(DocxIO.SaveAsNewDocument(report, document, withHeader, out error), "вариант с шапкой сохранён: " + error);

            ZoneReading reading = ReportReader.Read(withHeader, model, null);
            Check.Equal("Тестова Т.Т.", reading.HeaderSigner, "ФИО прочитано из шапки отчёта");
            List<AcceptedZone> zones = new List<AcceptedZone>();
            zones.Add(Accept("01", "v1", reading));
            PilotSummary summary = SummaryEngine.Build(model, zones, "II полугодие");
            Check.Equal(1, summary.Themes.Count, "одна тема");
            Check.Equal("Тестова Т.Т.", summary.Themes[0].SourceLabel, "метка темы — ФИО из шапки");
        }

        // Body: the first table with one cell, then a second table with one cell.
        private static XDocument ServiceTableDoc(string firstCellText, string secondCellText)
        {
            XNamespace w = DocxIO.W;
            return new XDocument(new XElement(w + "document", new XElement(w + "body",
                OneCellTableXml(w, firstCellText), OneCellTableXml(w, secondCellText))));
        }

        private static XElement OneCellTableXml(XNamespace w, string text)
        {
            return new XElement(w + "tbl", new XElement(w + "tr", new XElement(w + "tc",
                new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", text))))));
        }

        private static XDocument HeaderDocument(string paragraphText)
        {
            XNamespace w = DocxIO.W;
            return new XDocument(new XElement(w + "document", new XElement(w + "body",
                new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", paragraphText))),
                new XElement(w + "tbl"))));
        }

        // ---------------------------------------------------------------- 43
        private static void TestThemesMergedMark()
        {
            string folder = Folder("themes-merged");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            // Row 1: one «+» physically spans two graphs (ИНФОРМ. ПИСЬМО and ОБЗОР): ambiguous, not counted twice.
            // Row 2: «+» in МЕТОД only: a plain mark, carried once.
            // Row 4 (ТЕМА В): «+» restarts a vertical merge that continues into row 5 (ТЕМА Г): copied into the row below, so blocked.
            List<TableSpec> tables = SyntheticForm.Build();
            TableSpec themes = new TableSpec();
            themes.Columns = 4;
            themes.Rows.Add(SyntheticDocx.R(SyntheticDocx.C("НАЗВАНИЕ ТЕМЫ"), SyntheticDocx.C("ИНФОРМ. ПИСЬМО"),
                SyntheticDocx.C("ОБЗОР"), SyntheticDocx.C("МЕТОД. РЕКОМЕНДАЦИИ")));
            themes.Rows.Add(SyntheticDocx.R(SyntheticDocx.C("ТЕМА А"), SyntheticDocx.C("+", 2), SyntheticDocx.C("")));
            themes.Rows.Add(SyntheticDocx.R(SyntheticDocx.C("ТЕМА Б"), SyntheticDocx.C(""), SyntheticDocx.C(""), SyntheticDocx.C("+")));
            themes.Rows.Add(SyntheticDocx.R(SyntheticDocx.C("ТЕМА В"), SyntheticDocx.C("+", 1, "restart"), SyntheticDocx.C(""), SyntheticDocx.C("")));
            themes.Rows.Add(SyntheticDocx.R(SyntheticDocx.C("ТЕМА Г"), SyntheticDocx.C("", 1, "cont"), SyntheticDocx.C("+"), SyntheticDocx.C("")));
            tables[tables.Count - 1] = themes;
            string path = Path.Combine(folder, "merged.docx");
            SyntheticDocx.Save(path, "Синтетический бланк", tables, SyntheticForm.Constant("1"));

            ZoneReading reading = ReportReader.Read(path, model, null);
            Check.True(HasError(reading, "themes-merged-mark"), "объединённый по горизонтали и по вертикали знак — ошибка");
            Check.True(HasMessage(reading, "themes-merged-mark", "строка 2 таблицы тем"), "горизонтальный знак указывает строку 2");
            Check.True(HasMessage(reading, "themes-merged-mark", "строка 4 таблицы тем"), "вертикальный знак указывает строку 4 (ТЕМА В)");
            Check.True(ErrorHasSource(reading, "themes-merged-mark"), "диагностика несёт SourceRef ячейки");
            Check.False(ThemeCarried(reading, "ТЕМА А"), "тема с объединённым «+» не переносится");
            Check.False(ThemeCarried(reading, "ТЕМА В"), "тема с вертикальным «+» не переносится");
            Check.False(ThemeCarried(reading, "ТЕМА Г"), "тема под вертикальным «+» не получает отметку-дубль");

            // Plain row still carried, once, with its single category.
            Check.True(ThemeCarried(reading, "ТЕМА Б"), "обычная строка с одним «+» переносится");
            int marks = 0;
            for (int i = 0; i < reading.Themes.Count; i++)
            {
                if (reading.Themes[i].Title == "ТЕМА Б") marks = reading.Themes[i].Categories.Count;
            }
            Check.Equal(1, marks, "у ТЕМА Б ровно одна категория");
        }

        // ---------------------------------------------------------------- 44
        private static void TestThemesExampleRowSkipped()
        {
            string folder = Folder("themes-example");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            // The training row of the blank is not a theme: it is not carried, its «+» give no error, a normal row is carried.
            string example = "Например (расследование преступлений в сфере жилищно-коммунального хозяйства)";
            string[] headers = { "НАЗВАНИЕ ТЕМЫ", "ИНФОРМ. ПИСЬМО", "ОБЗОР", "МЕТОД. РЕКОМЕНДАЦИИ" };
            string[][] rows = {
                new string[] { example, "+", "+", "" },
                new string[] { "ТЕМА 1", "+", "", "" }
            };
            string report = MakeReportWithThemes(folder, "example.docx", headers, rows);
            ZoneReading reading = ReportReader.Read(report, model, null);
            Check.False(ThemeCarried(reading, example), "учебная строка не переносится");
            Check.False(AnyError(reading), "«+» учебной строки не дают ошибки");
            Check.True(ThemeCarried(reading, "ТЕМА 1"), "обычная тема переносится");
            Check.True(ThemeIssueFound(reading, Severity.Info, "themes-example-skipped", "Например"), "пропуск назван в сообщении");
        }

        private static bool ErrorHasSource(ZoneReading reading, string code)
        {
            for (int i = 0; i < reading.Issues.Count; i++)
            {
                Issue issue = reading.Issues[i];
                if (issue.Code == code && issue.Severity == Severity.Error && issue.Source != null) return true;
            }
            return false;
        }

        private static bool ThemeCarried(ZoneReading reading, string title)
        {
            for (int i = 0; i < reading.Themes.Count; i++)
            {
                if (reading.Themes[i].Title == title) return true;
            }
            return false;
        }

        private static bool AnyError(ZoneReading reading)
        {
            for (int i = 0; i < reading.Issues.Count; i++)
            {
                if (reading.Issues[i].Severity == Severity.Error) return true;
            }
            return false;
        }

        private static bool HasError(ZoneReading reading, string code)
        {
            return ThemeIssueFound(reading, Severity.Error, code, null);
        }

        private static bool HasWarning(ZoneReading reading, string code)
        {
            return ThemeIssueFound(reading, Severity.Warning, code, null);
        }

        private static bool HasMessage(ZoneReading reading, string code, string fragment)
        {
            return ThemeIssueFound(reading, Severity.Error, code, fragment);
        }

        private static bool ThemeIssueFound(ZoneReading reading, Severity severity, string code, string fragment)
        {
            for (int i = 0; i < reading.Issues.Count; i++)
            {
                Issue issue = reading.Issues[i];
                if (issue.Code != code || issue.Severity != severity) continue;
                if (fragment == null || (issue.Message != null && issue.Message.IndexOf(fragment, StringComparison.Ordinal) >= 0)) return true;
            }
            return false;
        }

        private static bool Has(List<string> list, string value)
        {
            for (int i = 0; i < list.Count; i++)
            {
                if (string.Equals(list[i], value, StringComparison.Ordinal)) return true;
            }
            return false;
        }

        /// <summary>A report whose section 3.2 table is given explicitly (headings and rows); the rest is the blank.</summary>
        private static string MakeReportWithThemes(string folder, string name, string[] headers, string[][] rows)
        {
            List<TableSpec> tables = SyntheticForm.Build();
            tables[tables.Count - 1] = ThemesSpec(headers, rows);
            string path = Path.Combine(folder, name);
            SyntheticDocx.Save(path, "Синтетический бланк", tables, SyntheticForm.Constant("1"));
            return path;
        }

        private static TableSpec ThemesSpec(string[] headers, string[][] rows)
        {
            TableSpec t = new TableSpec();
            t.Columns = headers.Length;

            List<CellSpec> head = new List<CellSpec>();
            for (int i = 0; i < headers.Length; i++) head.Add(SyntheticDocx.C(headers[i]));
            t.Rows.Add(SyntheticDocx.R(head.ToArray()));

            for (int r = 0; r < rows.Length; r++)
            {
                List<CellSpec> cells = new List<CellSpec>();
                for (int c = 0; c < rows[r].Length; c++) cells.Add(SyntheticDocx.C(rows[r][c]));
                t.Rows.Add(SyntheticDocx.R(cells.ToArray()));
            }
            return t;
        }

        // ---------------------------------------------------------------- 16
        private static void TestRowBindingResolution()
        {
            string folder = Folder("binding");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            List<TableSpec> spec = SyntheticForm.Build();
            SyntheticForm.RenameRow(spec, 2, 3, 1, "ПУНКТ 1 ПЕРЕИМЕНОВАН"); // T3, row with "С УЧАСТИЕМ"
            string reportPath = Path.Combine(folder, "renamed.docx");
            SyntheticDocx.Save(reportPath, "Синтетический бланк", spec, SyntheticForm.Constant("6"));

            ZoneReading broken = ReportReader.Read(reportPath, model, null);
            Check.True(broken.Readable, "файл с переименованной строкой читается");
            Check.True(broken.UnmatchedRows.Count > 0, "неопознанная строка попала в карантин");
            Check.False(broken.StructureComplete, "структура помечена как неполная");
            Check.True(broken.CountOf(ValueState.MissingRow) > 0, "каноническая строка помечена как отсутствующая");
            Check.Equal(0, broken.CountOf(ValueState.InvalidText), "числа при этом корректны");

            string reportKey = null;
            foreach (KeyValuePair<string, string> kv in broken.UnmatchedRows) reportKey = kv.Key;
            Check.True(reportKey != null, "ключ неопознанной строки получен");

            RowModel canonical = null;
            for (int i = 0; i < model.FindTable("T3").Rows.Count; i++)
            {
                RowModel r = model.FindTable("T3").Rows[i];
                if (r.Block == "НАПРАВЛЕНИЕ 1" && r.DisplayPath.IndexOf("С УЧАСТИЕМ", StringComparison.Ordinal) >= 0) canonical = r;
            }
            Check.True(canonical != null, "каноническая строка для привязки найдена");

            Dictionary<string, string> bindings = new Dictionary<string, string>();
            bindings[reportKey] = canonical.Key;

            ZoneReading fixedZone = ReportReader.Read(reportPath, model, bindings);
            Check.Equal(0, fixedZone.UnmatchedRows.Count, "после привязки неопознанных строк нет");
            Check.Equal(0, fixedZone.CountOf(ValueState.MissingRow), "после привязки нет отсутствующих строк");

            CellModel cell = FindColumnCell(model, canonical, "D01");
            Check.True(cell != null, "позиция D01 привязанной строки найдена");
            if (cell != null)
            {
                CellReading r = fixedZone.FindReading(cell.FieldKey);
                Check.True(r != null && r.Countable, "значение привязанной строки посчитано");
                if (r != null && r.Countable) Check.Equal(6, r.Number, "значение привязанной строки = 6");
            }
        }

        // ---------------------------------------------------------------- 17
        private static void TestCsvProtocol()
        {
            string folder = Folder("csv");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            string a = MakeReport(folder, "zone-a.docx", SyntheticForm.Constant("2"));
            ZoneReading ra = ReportReader.Read(a, model, null);

            ReportSet set = new ReportSet();
            ZoneSlot slot = new ZoneSlot();
            slot.FilePath = a; slot.FileName = "zone-a.docx"; slot.Sha256 = ra.Sha256;
            slot.Reading = ra; slot.Zone = "01"; slot.Version = "v1"; slot.Accepted = true;
            ReportSet.Describe(slot);
            set.Slots.Add(slot);

            List<AcceptedZone> zones = new List<AcceptedZone>();
            zones.Add(Accept("01", "v1", ra));
            PilotSummary summary = SummaryEngine.Build(model, zones, "2025-Q4");

            string csvPath = Path.Combine(Folder("csv-out"), "protocol.csv");
            string error;
            bool ok = CsvProtocol.Write(csvPath, summary, set, out error);
            Check.True(ok, "CSV записан: " + error);
            Check.True(File.Exists(csvPath), "файл CSV существует");

            string text = File.ReadAllText(csvPath, Encoding.UTF8);
            Check.Contains(text, "MARKER", "есть строка-маркер");
            Check.Contains(text, "ТЕСТОВЫЙ", "в протоколе явно указан тестовый режим");
            Check.Contains(text, "FIELD", "есть строки полей");
            Check.Contains(text, "THEME", "есть строки раздела 3.2");

            Check.Equal("'=cmd", CsvProtocol.Escape("=cmd"), "формула нейтрализована");
            Check.Equal("\"a;b\"", CsvProtocol.Escape("a;b"), "разделитель экранирован");
        }

        // ---------------------------------------------------------------- 21
        private static void TestCompactKeys()
        {
            // Rules of TextNorm.Key: spaces, punctuation and case do not change identity; digits do.
            Check.True(TextNorm.Key("Всего(ст.ст. 105-107 УК РФ)") == TextNorm.Key("Всег о( ст.ст . 105-107 УК РФ)"),
                       "«Всего(ст.ст. 105-107 УК РФ)» и разорванный вариант дают один ключ");
            Check.True(TextNorm.Key("Назн. судебн. эксп.-з") == TextNorm.Key("НАЗН . СУДЕБН ЭКСП -З"),
                       "точки и пробелы в «Назн. судебн. эксп.-з» не меняют ключ");
            Check.True(TextNorm.Key("105-107") == TextNorm.Key("105 \u2013 107"),
                       "тире и пробелы вокруг диапазона 105-107 не меняют ключ");
            Check.True(TextNorm.Key("ст. 105") != TextNorm.Key("ст. 107"),
                       "смысловые цифры сохраняются: ст. 105 и ст. 107 — разные ключи");
            Check.True(TextNorm.Key("из них:") == TextNorm.Key("ИЗ НИХ"), "маркер «из них» с двоеточием и без — один ключ");
            Check.True(TextNorm.Key("в т.ч.") == TextNorm.Key("В Т.Ч"), "маркер «в т.ч.» в любом написании — один ключ");
            Check.True(TextNorm.Key("ё") == TextNorm.Key("Е"), "ё и е совпадают");
            Check.True(TextNorm.Key("   ") == string.Empty, "пустая подпись даёт пустой ключ");
            Check.True(TextNorm.Key("А|Б").IndexOf('|') < 0, "разделитель пути не попадает в ключ");
            // Latin look-alikes are not folded into Cyrillic: no guessing.
            Check.True(TextNorm.Key("ВСЕГО") != TextNorm.Key("BCEГО"), "латиница не приравнивается к кириллице");

            string folder = Folder("compact");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            // Same identity with other spacing and punctuation: recognised without any binding.
            List<TableSpec> variant = SyntheticForm.Build();
            SyntheticForm.RenameRow(variant, 2, 3, 1, "с  участи ем .");   // T3, «С УЧАСТИЕМ»
            string variantPath = Path.Combine(folder, "variant.docx");
            SyntheticDocx.Save(variantPath, "Синтетический бланк", variant, SyntheticForm.Constant("6"));
            ZoneReading same = ReportReader.Read(variantPath, model, null);
            Check.True(same.Readable, "файл с другим написанием подписи читается");
            Check.Equal(0, same.UnmatchedRows.Count, "другое написание опознано без привязки");
            Check.Equal(0, same.CountOf(ValueState.MissingRow), "строка шаблона не помечена как отсутствующая");

            // Two report rows that resolve to ONE template row must block the zone, never be dropped silently.
            List<TableSpec> clash = SyntheticForm.Build();
            clash[2].Rows.Insert(4, SyntheticDocx.R(SyntheticDocx.D("", 1, "cont"), SyntheticDocx.C("С УЧАСТИЕМ", 2)));
            string clashPath = Path.Combine(folder, "clash.docx");
            SyntheticDocx.Save(clashPath, "Синтетический бланк", clash, SyntheticForm.Constant("6"));
            ZoneReading collide = ReportReader.Read(clashPath, model, null);
            bool blocked = false;
            for (int i = 0; i < collide.Issues.Count; i++)
            {
                if (collide.Issues[i].Code == "row-collision" && collide.Issues[i].Severity == Severity.Error) blocked = true;
            }
            Check.True(blocked, "две строки отчёта на одну строку шаблона блокируют зону (row-collision)");
        }

        // ---------------------------------------------------------------- 22
        private static void TestLegacyDocNoChange()
        {
            // A file with the real OLE2/CFB signature but no document inside. The source must never be
            // changed, and whatever Word does with it (absent, or refusing the file), the zone must be blocked
            // with a readable error and an action, not read as an empty or partial report.
            string folder = Folder("legacy-doc");
            string templatePath = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(templatePath);

            byte[] bytes = new byte[512];
            byte[] signature = new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };
            Array.Copy(signature, bytes, signature.Length);
            string doc = Path.Combine(folder, "legacy.doc");
            File.WriteAllBytes(doc, bytes);
            string before = Hashing.Sha256File(doc);

            string docx;
            string error;
            bool ok = LegacyDocConverter.TryConvert(doc, out docx, out error);
            Check.False(ok, "неподдельный .doc не конвертируется");
            Check.True(!string.IsNullOrEmpty(error), "причина и действие написаны в тексте ошибки");
            Check.True(docx == null, "временная копия не создана");
            Check.Equal(before, Hashing.Sha256File(doc), "исходный .doc не изменён");

            ZoneReading zone = ReportReader.Read(doc, model, null);
            Check.False(zone.Readable, "зона с .doc без чтения не считается прочитанной");
            Check.Equal(before, zone.Sha256, "хеш относится к исходному файлу");
            bool blocked = false;
            for (int i = 0; i < zone.Issues.Count; i++)
            {
                if (zone.Issues[i].Code == "doc-convert" && zone.Issues[i].Severity == Severity.Error) blocked = true;
            }
            Check.True(blocked, "ошибка конвертации блокирует зону");
            Check.Equal(before, Hashing.Sha256File(doc), "исходный .doc не изменён после чтения");
        }

        // ---------------------------------------------------------------- 23
        private static void TestCellText()
        {
            XNamespace w = DocxIO.W;
            // A number split across runs of one paragraph («7» + «2») is one number.
            XElement split = new XElement(w + "tc",
                new XElement(w + "p",
                    new XElement(w + "r", new XElement(w + "t", "7")),
                    new XElement(w + "r", new XElement(w + "t", "2"))));
            Check.Equal("72", GridTable.ReadCellText(split), "runs одного абзаца склеиваются без пробела");

            // A real tab and a real line break are kept as separators, so «7<tab>2» is not the number 72.
            XElement tabbed = new XElement(w + "tc",
                new XElement(w + "p",
                    new XElement(w + "r", new XElement(w + "t", "7")),
                    new XElement(w + "r", new XElement(w + "tab")),
                    new XElement(w + "r", new XElement(w + "t", "2"))));
            Check.Equal("7\t2", GridTable.ReadCellText(tabbed), "настоящая табуляция сохраняется");

            XElement broken = new XElement(w + "tc",
                new XElement(w + "p",
                    new XElement(w + "r", new XElement(w + "t", "ИЗ"), new XElement(w + "br")),
                    new XElement(w + "r", new XElement(w + "t", " НИХ"))));
            Check.Equal("ИЗ\n НИХ", GridTable.ReadCellText(broken), "разрыв строки сохраняется, пробел из w:t остаётся");

            // Two paragraphs: a paragraph boundary is a separator, not part of a number.
            XElement two = new XElement(w + "tc",
                new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "7"))),
                new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "2"))));
            Check.Equal("7\n2", GridTable.ReadCellText(two), "абзац разделяет текст");
            Check.True(TextNorm.TryParseCount(GridTable.ReadCellText(split), out long joined) && joined == 72,
                       "склеенная ячейка читается как 72");
            Check.True(!TextNorm.TryParseCount(GridTable.ReadCellText(tabbed), out long notNumber),
                       "7 и 2 через табуляцию не читаются как число");
        }

        // ---------------------------------------------------------------- 24
        private static void TestLabelDiagnostics()
        {
            // The label «Всего (ст.ст. 105-107 УК РФ) 0»: the number stays in the key and is never dropped.
            Check.Equal("ВСЕГОСТСТ105-107УКРФ0", TextNorm.Key("Всего (ст.ст. 105-107 УК РФ) 0"), "число в подписи остаётся в ключе");
            Check.Equal("ВСЕГОСТСТ105-107УКРФ", ReportReader.WithoutTrailingDigits("ВСЕГОСТСТ105-107УКРФ0"), "хвостовое число отделяется только для диагноза");
            Check.Equal("ВСЕГОСТСТ105-107УКРФ", ReportReader.WithoutTrailingDigits("ВСЕГОСТСТ105-107УКРФ"), "ключ без хвоста не меняется");
            Check.Equal(string.Empty, ReportReader.WithoutTrailingDigits(string.Empty), "пустой ключ");

            // Rows under a total: the total's key is a prefix followed by '|'; the sibling with the same text is not below it.
            TableModel table = new TableModel();
            table.Rows.Add(MakeRow("БЛОК|ВСЕГО"));
            table.Rows.Add(MakeRow("БЛОК|ВСЕГО|ИЗНИХ"));
            table.Rows.Add(MakeRow("БЛОК|ВСЕГО|ИЗНИХ|ПРОШЛЫХ"));
            table.Rows.Add(MakeRow("БЛОК|ВСЕГОX"));
            table.Rows.Add(MakeRow("БЛОК|ДРУГОЕ"));
            Check.Equal(2, ReportReader.CountRowsBelow(table, "БЛОК|ВСЕГО"), "строки под итогом считаются по ключу");
            Check.Equal(0, ReportReader.CountRowsBelow(table, "БЛОК|ДРУГОЕ"), "без дочерних строк");
        }

        private static RowModel MakeRow(string key)
        {
            RowModel row = new RowModel();
            row.Key = key;
            row.DisplayPath = key;
            return row;
        }

        // ---------------------------------------------------------------- 25
        private static void TestEmptyCellsAreZero()
        {
            string templateDir = Folder("empty-tpl");
            string template = MakeTemplate(templateDir);
            string outDir = Path.Combine(_root, "empty-out");

            // Two reports, each with empty cells (the first value of every table) and otherwise «2» / «5».
            string inDir = Folder("empty-in");
            MakeReport(inDir, "Зона 1.docx", (t, r, o) => o == 0 ? "" : "2");
            MakeReport(inDir, "Зона 2.docx", (t, r, o) => o == 0 ? "" : "5");

            // 1. By default a recognised empty cell is 0: the summary is built and complete; the protocol lists each empty cell.
            QuickRunRequest request = new QuickRunRequest();
            request.TemplatePath = template; request.InputFolder = inDir; request.OutputFolder = outDir; request.PeriodLabel = "p";
            QuickRunResult res = QuickRun.Run(request);
            Check.True(res.Built, "пустые распознанные ячейки не блокируют свод: " + ProblemsText(res));
            Check.True(File.Exists(res.OutputPath), "свод записан");
            Check.True(res.ProtocolPath.Length > 0 && File.Exists(res.ProtocolPath), "протокол записан рядом");
            Check.False(res.StatusLine.Contains("НЕПОЛНЫЙ"), "пустые = 0: свод не помечен неполным");
            Check.Contains(res.StatusLine, "Пустые ячейки приняты как 0", "статус называет пустые ячейки");
            string protocol = File.ReadAllText(res.ProtocolPath, Encoding.UTF8);
            Check.Contains(protocol, "EMPTY;", "каждая пустая ячейка перечислена в протоколе");

            // 2. Nothing filled at all: every position is 0, the summary is still built and complete, not an error.
            string emptyIn = Folder("empty-all");
            MakeReport(emptyIn, "Зона 1.docx", (t, r, o) => "");
            QuickRunRequest empty = new QuickRunRequest();
            empty.TemplatePath = template; empty.InputFolder = emptyIn; empty.OutputFolder = outDir; empty.PeriodLabel = "p";
            QuickRunResult emptyRes = QuickRun.Run(empty);
            Check.True(emptyRes.Built, "без единого значения свод собирается (пусто = 0): " + ProblemsText(emptyRes));
            Check.False(emptyRes.StatusLine.Contains("НЕПОЛНЫЙ"), "без значений всё равно полный свод: пусто = 0");

            // 3. A mistyped number (digits present) still blocks: nothing is guessed.
            string badIn = Folder("empty-bad");
            MakeReport(badIn, "Зона 1.docx", (t, r, o) => o == 0 ? "" : "7/");
            QuickRunRequest bad = new QuickRunRequest();
            bad.TemplatePath = template; bad.InputFolder = badIn; bad.OutputFolder = outDir; bad.PeriodLabel = "p";
            QuickRunResult badRes = QuickRun.Run(bad);
            Check.False(badRes.Built, "нечисловое значение с цифрами блокирует");
            Check.Contains(ProblemsText(badRes), "7/", "значение названо в списке");
        }

        // ---------------------------------------------------------------- 29
        private static void TestBandByNamedWidth()
        {
            string folder = Folder("band-named");
            string template = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(template);

            List<TableSpec> tables = SyntheticForm.Build();
            int bandTable = -1;
            int bandRow = -1;
            for (int t = 0; t < tables.Count && bandTable < 0; t++)
            {
                for (int r = 1; r < tables[t].Rows.Count; r++)
                {
                    RowSpec candidate = tables[t].Rows[r];
                    if (candidate.Cells.Count == 1 && candidate.Cells[0].Span == tables[t].Columns)
                    {
                        bandTable = t;
                        bandRow = r;
                        break;
                    }
                }
            }
            Check.True(bandTable >= 0, "в синтетическом бланке есть секционная полоса");

            // The report's tblGrid is one position wider than its named graphs; the band still spans the named width.
            tables[bandTable].Columns = tables[bandTable].Columns + 1;
            int dataRow = -1;
            for (int r = bandRow + 1; r < tables[bandTable].Rows.Count && dataRow < 0; r++)
            {
                if (tables[bandTable].Rows[r].Cells.Count > 1) dataRow = r;
            }
            Check.True(dataRow >= 0, "после полосы есть строка данных");
            tables[bandTable].Rows[dataRow].Cells.Add(SyntheticDocx.C("1/3"));

            string report = Path.Combine(folder, "band-named-report.docx");
            SyntheticDocx.Save(report, "Синтетический бланк", tables, SyntheticForm.Constant("2"));

            ZoneReading reading = ReportReader.Read(report, model, null);
            Check.Equal(0, reading.UnmatchedRows.Count, "полоса по ширине именованных граф: неузнанных строк нет");

            bool isolated = false;
            for (int i = 0; i < reading.Orphans.Count; i++)
            {
                if (reading.Orphans[i].Raw == "1/3") isolated = true;
            }
            Check.True(isolated, "хвостовое 1/3 записано изолированным значением");

            bool assigned = false;
            for (int i = 0; i < reading.Cells.Count; i++)
            {
                if (reading.Cells[i].Raw == "1/3") assigned = true;
            }
            Check.False(assigned, "хвостовое 1/3 не назначено ни одной графе");
        }

        // ---------------------------------------------------------------- 30 and 31
        /// <summary>Index of the numeric table of the synthetic blank that the shift tests replace.</summary>
        private const int ShiftIndex = 4;

        /// <summary>One table: headings «Р1..Р4», «А» (one position) and «Б» (two positions); the row «СТРОКА».</summary>
        private static TableSpec ShiftBlank()
        {
            TableSpec t = new TableSpec();
            t.Columns = 8;

            RowSpec head = new RowSpec();
            head.Cells.Add(SyntheticDocx.C(""));
            head.Cells.Add(SyntheticDocx.C("Р1"));
            head.Cells.Add(SyntheticDocx.C("Р2"));
            head.Cells.Add(SyntheticDocx.C("Р3"));
            head.Cells.Add(SyntheticDocx.C("Р4"));
            head.Cells.Add(SyntheticDocx.C("А"));
            head.Cells.Add(SyntheticDocx.C("Б", 2));
            t.Rows.Add(head);

            RowSpec row = new RowSpec();
            row.Cells.Add(SyntheticDocx.C("СТРОКА"));
            for (int i = 0; i < 4; i++) row.Cells.Add(SyntheticDocx.C("#"));
            row.Cells.Add(SyntheticDocx.C("#"));
            row.Cells.Add(SyntheticDocx.C("#", 2));
            t.Rows.Add(row);
            return t;
        }

        /// <summary>The same headings; the row's physical cells are given explicitly (text, span) after «Р1..Р4».</summary>
        private static TableSpec ShiftReport(params CellSpec[] tail)
        {
            TableSpec t = ShiftBlank();
            RowSpec row = new RowSpec();
            row.Cells.Add(SyntheticDocx.C("СТРОКА"));
            for (int i = 0; i < 4; i++) row.Cells.Add(SyntheticDocx.C("2"));
            for (int i = 0; i < tail.Length; i++) row.Cells.Add(tail[i]);
            t.Rows[1] = row;
            return t;
        }

        private static CellReading FindInShift(ZoneReading reading, string tableKey, string column)
        {
            for (int i = 0; i < reading.Cells.Count; i++)
            {
                CellReading c = reading.Cells[i];
                if (c.TableKey == tableKey && c.ColumnKey == column) return c;
            }
            return null;
        }

        private static void TestShiftedPairTwoByTwo()
        {
            string folder = Folder("shift-2x2");
            List<TableSpec> blank = SyntheticForm.Build();
            blank[ShiftIndex] = ShiftBlank();   // a numeric table: the blank keeps 6 tables and 4 numeric ones
            string template = Path.Combine(folder, "template.docx");
            SyntheticDocx.Save(template, "Синтетический бланк", blank, SyntheticForm.Constant("0"));
            TemplateModel model = TemplateExtractor.Extract(template);
            Check.True(model.Tables.Count == 6, "бланк с заменённой числовой таблицей читается");
            string key = model.Tables[ShiftIndex].TableKey;

            // Heading «А» is [5], heading «Б» is [6-7]; the report's cells are [5-6] and [7]: the boundary moved by one.
            List<TableSpec> report = SyntheticForm.Build();
            report[ShiftIndex] = ShiftReport(SyntheticDocx.C("3", 2), SyntheticDocx.C("4"));
            string reportPath = Path.Combine(folder, "shift-report.docx");
            SyntheticDocx.Save(reportPath, "Синтетический бланк", report, SyntheticForm.Constant("0"));

            ZoneReading reading = ReportReader.Read(reportPath, model, null);
            CellReading a = FindInShift(reading, key, "А");
            CellReading b = FindInShift(reading, key, "Б");
            Check.True(a != null && b != null, "обе графы найдены в строке");
            Check.True(a.State == ValueState.Number, "А: 2→2 сопоставлено, значение читается");
            Check.Equal("3", a.Raw, "А получает физическую ячейку [5-6] целиком");
            Check.True(b.State == ValueState.Number, "Б: 2→2 сопоставлено, значение читается");
            Check.Equal("4", b.Raw, "Б получает физическую ячейку [7]");
            Check.Contains(a.Note, "границы шапки и данных различаются", "в примечании указан сдвиг границ");

            int mismatch = 0;
            for (int i = 0; i < reading.Cells.Count; i++)
            {
                if (reading.Cells[i].TableKey == key && reading.Cells[i].State == ValueState.MergeMismatch) mismatch++;
            }
            Check.Equal(0, mismatch, "в таблице нет MergeMismatch после пары 2→2");
        }

        private static void TestShiftedBlockedWhenMerged()
        {
            string folder = Folder("shift-merged");
            List<TableSpec> blank = SyntheticForm.Build();
            blank[ShiftIndex] = ShiftBlank();   // a numeric table: the blank keeps 6 tables and 4 numeric ones
            string template = Path.Combine(folder, "template.docx");
            SyntheticDocx.Save(template, "Синтетический бланк", blank, SyntheticForm.Constant("0"));
            TemplateModel model = TemplateExtractor.Extract(template);
            Check.True(model.Tables.Count == 6, "бланк с заменённой числовой таблицей читается");
            string key = model.Tables[ShiftIndex].TableKey;

            // One physical cell [5-7] covers both headings: it is not one-to-one with the two graphs, so nothing is paired.
            List<TableSpec> report = SyntheticForm.Build();
            report[ShiftIndex] = ShiftReport(SyntheticDocx.C("3", 3));
            string reportPath = Path.Combine(folder, "merged-report.docx");
            SyntheticDocx.Save(reportPath, "Синтетический бланк", report, SyntheticForm.Constant("0"));

            ZoneReading reading = ReportReader.Read(reportPath, model, null);
            CellReading a = FindInShift(reading, key, "А");
            CellReading b = FindInShift(reading, key, "Б");
            Check.True(a != null && b != null, "обе графы найдены в строке");
            Check.True(a.State == ValueState.MergeMismatch, "А: не сопоставлено, блок");
            Check.True(b.State == ValueState.MergeMismatch, "Б: не сопоставлено, блок");
            Check.True(a.State != ValueState.Number && b.State != ValueState.Number, "ни одна графа не получает число молча");
        }

        // ---------------------------------------------------------------- 32 and 33
        private static void TestDigitFreeMarkSkipped()
        {
            string folder = Folder("mark-skip");
            string template = MakeTemplate(folder);

            // A. Every «/» has a number in the other zone: the mark is skipped (not zero, not counted), the summary is NOT incomplete.
            string inDir = Folder("mark-in");
            Func<int, int, int, string> withMark = delegate (int t, int r, int o) { return o == 0 ? "/" : "2"; };
            Func<int, int, int, string> numbers = delegate (int t, int r, int o) { return "5"; };
            SyntheticDocx.Save(Path.Combine(inDir, "Зона 1.docx"), "Синтетический бланк", SyntheticForm.Build(), withMark);
            SyntheticDocx.Save(Path.Combine(inDir, "Зона 2.docx"), "Синтетический бланк", SyntheticForm.Build(), numbers);

            QuickRunRequest request = new QuickRunRequest();
            request.TemplatePath = template;
            request.InputFolder = inDir;
            request.OutputFolder = Folder("mark-out");
            request.PeriodLabel = "p";
            QuickRunResult result = QuickRun.Run(request);

            Check.True(result.Built, "отметка «/» не блокирует свод: " + ProblemsText(result));
            Check.False(result.StatusLine.Contains("НЕПОЛНЫЙ"), "одинокая «/» при значении в другой зоне не делает свод неполным");
            Check.Contains(result.StatusLine, "пропущены", "в статусе сказано, что отметка пропущена");
            Check.True(result.ProtocolPath.Length > 0 && File.Exists(result.ProtocolPath), "протокол записан");
            if (result.ProtocolPath.Length == 0 || !File.Exists(result.ProtocolPath)) return;

            string protocol = File.ReadAllText(result.ProtocolPath, Encoding.UTF8);
            Check.Contains(protocol, "SKIPPED;", "в протоколе есть строка пропуска");
            Check.Contains(protocol, ";/;", "исходный текст «/» сохранён в протоколе");
            Check.Contains(protocol, "не ноль", "причина записана");

            // B. A field with only «/» and no number in any zone has no total: it stays empty and the summary is incomplete.
            string onlyIn = Folder("mark-only");
            Func<int, int, int, string> onlyMark = delegate (int t, int r, int o) { return o == 0 ? "/" : "2"; };
            SyntheticDocx.Save(Path.Combine(onlyIn, "Зона 1.docx"), "Синтетический бланк", SyntheticForm.Build(), onlyMark);
            QuickRunRequest only = new QuickRunRequest();
            only.TemplatePath = template;
            only.InputFolder = onlyIn;
            only.OutputFolder = Folder("mark-only-out");
            only.PeriodLabel = "p";
            QuickRunResult onlyRes = QuickRun.Run(only);
            Check.True(onlyRes.Built, "поле без значения не блокирует, а делает свод неполным: " + ProblemsText(onlyRes));
            Check.Contains(onlyRes.StatusLine, "НЕПОЛНЫЙ", "поле только с «/» — свод неполный, ноль не подставлен");
        }

        private static void TestDigitBearingMistakeBlocks()
        {
            string folder = Folder("mistake");
            string template = MakeTemplate(folder);

            // «7/» has a digit: it is an unknown mistake, not a skipped mark.
            string inDir = Folder("mistake-in");
            Func<int, int, int, string> values = delegate (int t, int r, int o) { return o == 0 ? "7/" : "2"; };
            SyntheticDocx.Save(Path.Combine(inDir, "Зона 1.docx"), "Синтетический бланк", SyntheticForm.Build(), values);

            QuickRunRequest request = new QuickRunRequest();
            request.TemplatePath = template;
            request.InputFolder = inDir;
            request.OutputFolder = Folder("mistake-out");
            request.PeriodLabel = "p";
            QuickRunResult result = QuickRun.Run(request);

            Check.False(result.Built, "«7/» блокирует свод");
            string problems = ProblemsText(result);
            Check.Contains(problems, "не число", "запись названа неизвестной");
            Check.Contains(problems, "--exclude-field", "для неё предлагается только явное исключение поля");
        }

        // ---------------------------------------------------------------- 34
        private static void TestDigitFreeTextSkippedBothModes()
        {
            string template = MakeTemplate(Folder("skip-both"));

            // The first value of every row is «abc», the second is «/», everything else is 2.
            string inDir = Folder("skip-both-in");
            Func<int, int, int, string> values = delegate (int t, int r, int o)
            {
                if (o == 0) return "abc";
                if (o == 1) return "/";
                return "2";
            };
            SyntheticDocx.Save(Path.Combine(inDir, "Зона 1.docx"), "Синтетический бланк", SyntheticForm.Build(), values);

            for (int mode = 0; mode < 1; mode++)
            {
                QuickRunRequest request = new QuickRunRequest();
                request.TemplatePath = template;
                request.InputFolder = inDir;
                request.OutputFolder = Folder("skip-both-out" + mode.ToString());
                request.PeriodLabel = "p";
                QuickRunResult result = QuickRun.Run(request);

                string label = "по умолчанию";
                Check.True(result.Built, "«abc» и «/» не блокируют (" + label + "): " + ProblemsText(result));
                Check.False(ProblemsText(result).Contains("не число"), "«abc» и «/» не названы неизвестными (" + label + ")");
                Check.True(result.ProtocolPath.Length > 0 && File.Exists(result.ProtocolPath), "протокол записан (" + label + ")");
                if (result.ProtocolPath.Length == 0 || !File.Exists(result.ProtocolPath)) continue;

                string protocol = File.ReadAllText(result.ProtocolPath, Encoding.UTF8);
                Check.Contains(protocol, "SKIPPED;", "пропуски в протоколе (" + label + ")");
                Check.Contains(protocol, ";abc;", "«abc» сохранён в протоколе (" + label + ")");
                Check.Contains(protocol, ";/;", "«/» сохранён в протоколе (" + label + ")");
            }
        }

        // ---------------------------------------------------------------- 35
        private static void TestIsolatedConfirmedByField()
        {
            string folder = Folder("iso-confirm");
            string template = MakeTemplate(folder);

            // The same fixture as test 29: a section band with a trailing «1/3» beyond the named graphs.
            List<TableSpec> tables = SyntheticForm.Build();
            int bandTable = -1;
            int bandRow = -1;
            for (int t = 0; t < tables.Count && bandTable < 0; t++)
            {
                for (int r = 1; r < tables[t].Rows.Count; r++)
                {
                    RowSpec candidate = tables[t].Rows[r];
                    if (candidate.Cells.Count == 1 && candidate.Cells[0].Span == tables[t].Columns)
                    {
                        bandTable = t;
                        bandRow = r;
                        break;
                    }
                }
            }
            Check.True(bandTable >= 0, "в синтетическом бланке есть секционная полоса");
            tables[bandTable].Columns = tables[bandTable].Columns + 1;
            int dataRow = -1;
            for (int r = bandRow + 1; r < tables[bandTable].Rows.Count && dataRow < 0; r++)
            {
                if (tables[bandTable].Rows[r].Cells.Count > 1) dataRow = r;
            }
            Check.True(dataRow >= 0, "после полосы есть строка данных");
            tables[bandTable].Rows[dataRow].Cells.Add(SyntheticDocx.C("1/3"));

            string inDir = Folder("iso-confirm-in");
            SyntheticDocx.Save(Path.Combine(inDir, "Зона 1.docx"), "Синтетический бланк", tables, SyntheticForm.Constant("2"));

            QuickRunRequest request = new QuickRunRequest();
            request.TemplatePath = template;
            request.InputFolder = inDir;
            request.OutputFolder = Folder("iso-confirm-out");
            request.PeriodLabel = "p";

            // 1. Without confirmation: blocked, and the number is offered for confirmation on its own.
            QuickRunResult blocked = QuickRun.Run(request);
            Check.False(blocked.Built, "неподтверждённое число блокирует свод");
            Check.Equal(1, blocked.BlockingIsolated.Count, "одна позиция ждёт подтверждения");
            Check.False(blocked.HasOtherBlocks, "других блокировок нет: диалог применим");
            if (blocked.BlockingIsolated.Count != 1) return;
            Check.True(blocked.BlockingIsolated[0].Raw == "1/3", "сырой текст 1/3 сохранён");

            // 2. Confirmed exactly this field: the summary is built, marked incomplete, and the protocol says so.
            request.ExcludedIsolated.Add(blocked.BlockingIsolated[0].Signature);
            QuickRunResult confirmed = QuickRun.Run(request);
            Check.True(confirmed.Built, "после подтверждения точной позиции свод собран: " + ProblemsText(confirmed));
            Check.Contains(confirmed.StatusLine, "НЕПОЛНЫЙ", "свод помечен неполным");
            if (!confirmed.Built || confirmed.ProtocolPath.Length == 0) return;
            string protocol = File.ReadAllText(confirmed.ProtocolPath, Encoding.UTF8);
            Check.Contains(protocol, "EXCLUDED", "исключение записано в протокол");
        }

        // ---------------------------------------------------------------- 36
        private static QuickRunResult RunFilled(string template, string input, string output)
        {
            QuickRunRequest request = new QuickRunRequest();
            request.TemplatePath = template;
            request.InputFolder = input;
            request.OutputFolder = output;
            request.PeriodLabel = "p";
            return QuickRun.Run(request);
        }

        private static string FieldLines(string protocolPath)
        {
            string[] lines = File.ReadAllLines(protocolPath, Encoding.UTF8);
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < lines.Length; i++)
            {
                if (lines[i].StartsWith("FIELD;", StringComparison.Ordinal)) sb.AppendLine(lines[i]);
            }
            return sb.ToString();
        }

        private static void TestBandTrailerIgnoredInFilledMode()
        {
            string template = MakeTemplate(Folder("ignored-band"));

            // The clean report: a full-width section band over the named graphs and nothing beyond the grid.
            List<TableSpec> clean = SyntheticForm.Build();
            int bandTable = -1;
            int bandRow = -1;
            for (int t = 0; t < clean.Count && bandTable < 0; t++)
            {
                for (int r = 1; r < clean[t].Rows.Count; r++)
                {
                    RowSpec candidate = clean[t].Rows[r];
                    if (candidate.Cells.Count == 1 && candidate.Cells[0].Span == clean[t].Columns)
                    {
                        bandTable = t;
                        bandRow = r;
                        break;
                    }
                }
            }
            Check.True(bandTable >= 0, "в синтетическом бланке есть секционная полоса");
            if (bandTable < 0) return;

            // The defective report, as in the DOC: the band's cell covers every named position; after it, beyond the grid,
            // several cells follow and the last one holds «1/3».
            List<TableSpec> dirty = SyntheticForm.Build();
            dirty[bandTable].Columns = dirty[bandTable].Columns + 2;
            dirty[bandTable].Rows[bandRow].Cells.Add(SyntheticDocx.C(""));
            dirty[bandTable].Rows[bandRow].Cells.Add(SyntheticDocx.C("1/3"));

            string cleanIn = Folder("ignored-clean-in");
            SyntheticDocx.Save(Path.Combine(cleanIn, "Зона 1.docx"), "Синтетический бланк", clean, SyntheticForm.Constant("2"));
            string dirtyIn = Folder("ignored-dirty-in");
            SyntheticDocx.Save(Path.Combine(dirtyIn, "Зона 1.docx"), "Синтетический бланк", dirty, SyntheticForm.Constant("2"));

            // The ordinary filled-cells run, with no exclusion of any kind.
            QuickRunResult cleanRes = RunFilled(template, cleanIn, Folder("ignored-clean-out"));
            QuickRunResult dirtyRes = RunFilled(template, dirtyIn, Folder("ignored-dirty-out"));

            Check.True(cleanRes.Built, "чистый отчёт собран: " + ProblemsText(cleanRes));
            Check.True(dirtyRes.Built, "хвост за подписанной сеткой не блокирует и не требует exclude-isolated: " + ProblemsText(dirtyRes));
            Check.Equal(0, dirtyRes.BlockingIsolated.Count, "хвост не предлагается к подтверждению");
            Check.Equal(0, dirtyRes.ExcludedIsolated.Count, "исключений не понадобилось");
            Check.Contains(dirtyRes.StatusLine, "проигнорировано", "в статусе сказано, что хвост проигнорирован");
            Check.True(cleanRes.StatusLine.Contains("НЕПОЛНЫЙ") == dirtyRes.StatusLine.Contains("НЕПОЛНЫЙ"),
                       "наличие хвоста не меняет полноту свода");

            if (!dirtyRes.Built || dirtyRes.ProtocolPath.Length == 0 || !File.Exists(dirtyRes.ProtocolPath)) return;
            if (!cleanRes.Built || cleanRes.ProtocolPath.Length == 0 || !File.Exists(cleanRes.ProtocolPath)) return;

            string dirtyProtocol = File.ReadAllText(dirtyRes.ProtocolPath, Encoding.UTF8);
            Check.Contains(dirtyProtocol, "IGNORED;", "хвост записан в протокол");
            Check.Contains(dirtyProtocol, ";1/3;", "сырой текст 1/3 записан в протокол");
            Check.Contains(dirtyProtocol, "вне таблицы", "указано, что это вне таблицы");
            Check.Contains(dirtyProtocol, "в сумму не входит", "указана причина: в сумму не входит");
            Check.False(dirtyProtocol.Contains("ISOLATED;"), "хвост не записан как изолированное значение");

            // Zero contribution: every FIELD line (sums, counts, states) is identical with and without the tail.
            string cleanFields = FieldLines(cleanRes.ProtocolPath);
            string dirtyFields = FieldLines(dirtyRes.ProtocolPath);
            Check.True(cleanFields.Length > 0, "в чистом протоколе есть строки полей");
            Check.Equal(cleanFields, dirtyFields, "хвост не меняет ни одного поля итога (ноль не подставлен)");
        }

        // ---------------------------------------------------------------- 37
        private static void TestSourceLocationPhysical()
        {
            string folder = Folder("source-loc");
            string template = MakeTemplate(folder);

            // The first numeric table of the blank: a row with a labelled first cell (it may span several graphs, as «ВСЕГО»
            // does) and a plain numeric cell after it. The physical cell number is the position among the row's cells,
            // whatever the graph span of the label.
            List<TableSpec> blank = SyntheticForm.Build();
            int table = 1;
            int row = -1;
            int col = -1;
            for (int r = 2; r < blank[table].Rows.Count && row < 0; r++)
            {
                RowSpec candidate = blank[table].Rows[r];
                if (candidate.Cells.Count < 2) continue;
                if (candidate.Cells[0].IsValue || candidate.Cells[0].Merge != null || candidate.Cells[0].Text.Length == 0) continue;
                for (int c = 1; c < candidate.Cells.Count && row < 0; c++)
                {
                    if (candidate.Cells[c].IsValue && candidate.Cells[c].Span == 1 && candidate.Cells[c].Merge == null)
                    {
                        row = r;
                        col = c;
                    }
                }
            }
            Check.True(row >= 0, "в синтетическом бланке есть простая строка с числовой ячейкой");
            if (row < 0) return;
            string label = blank[table].Rows[row].Cells[0].Text;

            // The report: a foreign table placed before the numeric tables. Every later table moves one place down,
            // so the canonical number (T2 = body table 2) and the physical number in this file (3) differ.
            List<TableSpec> extra = new List<TableSpec>();
            SyntheticForm.AddForeignTable(extra);
            List<TableSpec> report = SyntheticForm.Build();
            report.Insert(1, extra[0]);
            int reportTable = table + 1;
            report[reportTable].Rows[row].Cells[col].Text = "7/";

            string inDir = Folder("source-loc-in");
            SyntheticDocx.Save(Path.Combine(inDir, "Зона 1.docx"), "Синтетический бланк", report, SyntheticForm.Constant("2"));

            QuickRunRequest request = new QuickRunRequest();
            request.TemplatePath = template;
            request.InputFolder = inDir;
            request.OutputFolder = Folder("source-loc-out");
            request.PeriodLabel = "p";
            QuickRunResult result = QuickRun.Run(request);
            Check.False(result.Built, "нераспознанная ячейка «7/» блокирует свод");

            QuickProblem cellProblem = null;
            QuickProblem foreignProblem = null;
            for (int i = 0; i < result.Problems.Count; i++)
            {
                QuickProblem p = result.Problems[i];
                if (p.Where != null && p.Where.Raw == "7/") cellProblem = p;
                if (p.Problem.IndexOf("вне утверждённого шаблона", StringComparison.Ordinal) >= 0) foreignProblem = p;
            }

            Check.True(cellProblem != null && cellProblem.Where != null, "проблема ячейки имеет место в файле");
            if (cellProblem == null || cellProblem.Where == null) return;
            SourceRef where = cellProblem.Where;

            // The physical table number of this file, not the canonical one of the blank.
            Check.Equal(table + 2, where.Table, "номер таблицы физический: сдвинут лишней таблицей");
            Check.True(where.Table != table + 1, "номер не совпадает с каноническим T#");
            Check.Equal(row + 1, where.Row, "физический номер строки");
            Check.Equal(col + 1, where.Cell, "физический номер ячейки в строке");
            Check.Equal(TextNorm.Clean(label), where.RowLabel, "подпись строки для поиска Ctrl+F");
            Check.Equal("7/", where.Raw, "сырой текст ячейки");
            Check.Contains(where.Describe(), "таблица " + (table + 2), "описание называет физическую таблицу");
            Check.Equal(TextNorm.Clean(label), where.FindText(), "текст для Ctrl+F — подпись строки");

            Check.True(foreignProblem != null && foreignProblem.Where != null, "чужая таблица указана по месту");
            if (foreignProblem != null && foreignProblem.Where != null)
            {
                Check.Equal(2, foreignProblem.Where.Table, "чужая таблица стоит второй в файле");
            }
        }

        // ---------------------------------------------------------------- 38
        private static void TestMissingRowLocated()
        {
            string folder = Folder("missing-row-loc");
            string template = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(template);

            // A value row of the first numeric table is removed from the report: the row is missing, its table is known.
            List<TableSpec> report = SyntheticForm.Build();
            int table = 1;
            int removed = -1;
            for (int r = 2; r < report[table].Rows.Count && removed < 0; r++)
            {
                RowSpec candidate = report[table].Rows[r];
                if (candidate.Cells.Count > 1 && candidate.Cells[1].IsValue) removed = r;
            }
            Check.True(removed >= 0, "в синтетическом бланке есть строка для удаления");
            if (removed < 0) return;
            report[table].Rows.RemoveAt(removed);

            string path = Path.Combine(folder, "missing-row.docx");
            SyntheticDocx.Save(path, "Синтетический бланк", report, SyntheticForm.Constant("2"));

            ZoneReading reading = ReportReader.Read(path, model, null);
            int missing = 0;
            for (int i = 0; i < reading.Cells.Count; i++)
            {
                CellReading cell = reading.Cells[i];
                if (cell.State != ValueState.MissingRow) continue;
                missing++;
                Check.True(cell.Source != null, "пропавшая строка знает свою таблицу");
                if (cell.Source == null) continue;
                Check.Equal(table + 1, cell.Source.Table, "пропавшая строка: физическая таблица");
                Check.Equal(0, cell.Source.Row, "пропавшая строка: номера строки не выдумываем");
                Check.Equal(0, cell.Source.Cell, "пропавшая строка: ячейки не выдумываем");
            }
            Check.True(missing > 0, "пропавшая строка отмечена как MissingRow");

            // Word is not asked for a file that is not there; the answer says why, and gives no page.
            WordLookup lookup = WordLocator.Find(Path.Combine(folder, "нет-такого-файла.docx"), SourceRef.OfTable(1));
            Check.Equal(0, lookup.Page, "без файла страница не определяется");
            Check.True(lookup.Message.Length > 0, "причина отсутствия страницы сказана");
            Check.Equal(0, WordLocator.Find(path, null).Page, "без координаты страница не определяется");
        }

        // ---------------------------------------------------------------- 27
        private static void TestSectionBandTrailer()
        {
            string folder = Folder("band-trailer");
            string template = MakeTemplate(folder);
            TemplateModel model = TemplateExtractor.Extract(template);

            // The first section band of the blank (one cell spanning the whole grid, below the header row).
            List<TableSpec> tables = SyntheticForm.Build();
            int bandTable = -1;
            int bandRow = -1;
            for (int t = 0; t < tables.Count && bandTable < 0; t++)
            {
                for (int r = 1; r < tables[t].Rows.Count; r++)
                {
                    RowSpec candidate = tables[t].Rows[r];
                    if (candidate.Cells.Count == 1 && candidate.Cells[0].Span == tables[t].Columns)
                    {
                        bandTable = t;
                        bandRow = r;
                        break;
                    }
                }
            }
            Check.True(bandTable >= 0, "в синтетическом бланке есть секционная полоса");

            // The report: the same band, and a number after it beyond the grid (the physical row has one more cell).
            tables[bandTable].Rows[bandRow].Cells.Add(SyntheticDocx.C("1/3"));
            string report = Path.Combine(folder, "band-report.docx");
            SyntheticDocx.Save(report, "Синтетический бланк", tables, SyntheticForm.Constant("2"));

            ZoneReading reading = ReportReader.Read(report, model, null);
            Check.Equal(0, reading.UnmatchedRows.Count, "секционная полоса с хвостовой ячейкой не становится неузнанной строкой");

            // Behind a full-width band the number is a markup defect: ignored and listed, not an isolated value.
            bool ignoredTrailer = false;
            for (int i = 0; i < reading.IgnoredTrailers.Count; i++)
            {
                if (reading.IgnoredTrailers[i].Raw == "1/3") ignoredTrailer = true;
            }
            Check.True(ignoredTrailer, "хвост за подписанной сеткой записан как проигнорированный, с сырым текстом");
            bool isolated = false;
            for (int i = 0; i < reading.Orphans.Count; i++)
            {
                if (reading.Orphans[i].Raw == "1/3") isolated = true;
            }
            Check.False(isolated, "хвост за подписанной сеткой не становится изолированным значением");
        }

        // ---------------------------------------------------------------- 28
        private static void TestStructureDiagnostics()
        {
            string folder = Folder("struct-diag");
            string template = MakeTemplate(folder);

            // A label row (no merge, not a band) of the blank: the report will not have it.
            List<TableSpec> tables = SyntheticForm.Build();
            int table = -1;
            int row = -1;
            for (int t = 0; t < tables.Count && table < 0; t++)
            {
                for (int r = 2; r < tables[t].Rows.Count; r++)
                {
                    RowSpec candidate = tables[t].Rows[r];
                    if (candidate.Cells.Count < 2) continue;
                    CellSpec label = candidate.Cells[0];
                    if (label.IsValue || label.Merge != null || label.Span != 1 || label.Text.Length == 0) continue;
                    table = t;
                    row = r;
                    break;
                }
            }
            Check.True(table >= 0, "в синтетическом бланке есть строка с подписью");
            string removedLabel = tables[table].Rows[row].Cells[0].Text;

            List<TableSpec> report = SyntheticForm.Build();
            report[table].Rows.RemoveAt(row);
            string inDir = Folder("struct-in");
            SyntheticDocx.Save(Path.Combine(inDir, "Зона 1.docx"), "Синтетический бланк", report, SyntheticForm.Constant("2"));

            QuickRunRequest request = new QuickRunRequest();
            request.TemplatePath = template;
            request.InputFolder = inDir;
            request.OutputFolder = Path.Combine(_root, "struct-out");
            request.PeriodLabel = "p";
            QuickRunResult result = QuickRun.Run(request);

            Check.False(result.Built, "отчёт без строки бланка не сводится");
            string problems = ProblemsText(result);
            Check.Contains(problems, "структура отличается от бланка", "структура названа");
            Check.Contains(problems, removedLabel, "пропущенная строка названа в журнале по подписи");
        }

        // ---------------------------------------------------------------- 26
        private static string IssueCodes(ZoneReading zone)
        {
            List<string> codes = new List<string>();
            for (int i = 0; i < zone.Issues.Count; i++) codes.Add(zone.Issues[i].Code);
            return string.Join(", ", codes.ToArray());
        }

        private static bool HasIssue(ZoneReading zone, string code)
        {
            for (int i = 0; i < zone.Issues.Count; i++)
            {
                if (zone.Issues[i].Code == code) return true;
            }
            return false;
        }

        private static void TestTotalAliases()
        {
            string dir = Folder("alias-tpl");
            TemplateModel model = TemplateExtractor.Extract(MakeTemplate(dir));
            Check.True(model != null && model.IsValid, "бланк читается");
            string inDir = Folder("alias-in");

            // The total of block А without its label: the first row of the block, graphs filled, children unchanged.
            List<TableSpec> tables = SyntheticForm.Build();
            SyntheticForm.RenameRow(tables, 1, 2, 0, "");
            string unlabeled = Path.Combine(inDir, "unlabeled.docx");
            SyntheticDocx.Save(unlabeled, "Синтетический бланк", tables, SyntheticForm.Constant("2"));
            ZoneReading a = ReportReader.Read(unlabeled, model, null);
            Check.True(a.StructureComplete, "итог без подписи сопоставлен: " + IssueCodes(a));
            Check.True(HasIssue(a, "total-unlabeled-mapped"), "в журнале есть запись о сопоставлении");

            // The known total plus one trailing «0»: normalised, and the 0 is not moved into the numbers.
            tables = SyntheticForm.Build();
            SyntheticForm.RenameRow(tables, 1, 2, 0, "ВСЕГО0");
            string zero = Path.Combine(inDir, "zero.docx");
            SyntheticDocx.Save(zero, "Синтетический бланк", tables, SyntheticForm.Constant("2"));
            ZoneReading b = ReportReader.Read(zero, model, null);
            Check.True(b.StructureComplete, "«0» в подписи нормализован: " + IssueCodes(b));
            Check.True(HasIssue(b, "label-zero-normalized"), "в журнале записано, что 0 не перенесён");

            // Any other digit is not normalised: blocked, with the diagnosis.
            tables = SyntheticForm.Build();
            SyntheticForm.RenameRow(tables, 1, 2, 0, "ВСЕГО5");
            string five = Path.Combine(inDir, "five.docx");
            SyntheticDocx.Save(five, "Синтетический бланк", tables, SyntheticForm.Constant("2"));
            ZoneReading c = ReportReader.Read(five, model, null);
            Check.False(c.StructureComplete, "«5» в подписи не нормализуется");
            Check.True(HasIssue(c, "label-number"), "диагноз «число в подписи»");

            // A child row that loses its label collides with its sibling: blocked, nothing dropped silently.
            tables = SyntheticForm.Build();
            SyntheticForm.RenameRow(tables, 1, 4, 1, "");
            string collide = Path.Combine(inDir, "collide.docx");
            SyntheticDocx.Save(collide, "Синтетический бланк", tables, SyntheticForm.Constant("2"));
            ZoneReading d = ReportReader.Read(collide, model, null);
            Check.False(d.StructureComplete, "потерянная подпись дочерней строки блокирует");
        }
    }
}
