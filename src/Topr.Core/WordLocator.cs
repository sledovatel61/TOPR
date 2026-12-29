using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;

namespace Topr.Core
{
    public sealed class WordLookup
    {
        /// <summary>The page reported by Word for the verified place; 0 when it is not reliably known.</summary>
        public int Page;

        /// <summary>What happened, in one line for the operator.</summary>
        public string Message = string.Empty;
    }

    /// <summary>
    /// Finds a place in a report with an installed Microsoft Word, to show it to the operator.
    ///
    /// • The file is opened READ-ONLY, not added to the recent list, and never saved or changed by this code.
    ///   Word stays open with the place selected, so the operator can read it.
    /// • Macros are disabled (AutomationSecurity = ForceDisable). Word is reached late-bound: no Office reference.
    /// • The table is counted as Word counts top-level tables (NestingLevel = 1, document order). The row is read from
    ///   the table's cells that start in it (Rows.Item is not used: it fails on vertically merged tables). The cell is
    ///   the ONLY one in that row whose text equals the reader's raw text. The page is given ONLY when the row label and
    ///   the cell text Word shows match what the reader saw. Otherwise nothing is guessed: the message says where to look.
    /// • Without Word, or when anything fails, the result says so and no page is given.
    /// </summary>
    public static class WordLocator
    {
        private const string WordProgId = "Word.Application";
        private const int WdActiveEndPageNumber = 3;
        private const int WdAlertsNone = 0;
        private const int MsoAutomationSecurityForceDisable = 3;
        private const BindingFlags Call = BindingFlags.GetProperty | BindingFlags.InvokeMethod;

        public static WordLookup Find(string path, SourceRef where)
        {
            WordLookup result = new WordLookup();
            if (where == null || where.Table <= 0)
            {
                result.Message = "координата внутри файла не определена: проблема относится к файлу целиком. Страницу не определяю.";
                return result;
            }
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                result.Message = "файл не найден в папке отчётов. Страницу не определяю.";
                return result;
            }

            Type wordType = null;
            try { wordType = Type.GetTypeFromProgID(WordProgId); }
            catch (Exception) { wordType = null; }
            if (wordType == null)
            {
                result.Message = "Microsoft Word на этом компьютере не установлен, поэтому страницу не определяю. " +
                                 "Найдите место вручную: " + where.Describe() + ".";
                return result;
            }

            object app = null;
            object docs = null;
            try
            {
                app = Activator.CreateInstance(wordType);
                SetProperty(app, "Visible", true);
                SetProperty(app, "DisplayAlerts", WdAlertsNone);
                SetProperty(app, "AutomationSecurity", MsoAutomationSecurityForceDisable);

                docs = Get(app, "Documents");
                // Read-only, not added to the recent list. Nothing here saves the file.
                object doc = Invoke(docs, "Open", new object[] { Path.GetFullPath(path), false, true, false },
                                    new string[] { "FileName", "ConfirmConversions", "ReadOnly", "AddToRecentFiles" });

                object tables = Get(doc, "Tables");
                int tableCount = ToInt(Get(tables, "Count"));
                object target = null;
                int top = 0;
                for (int i = 1; i <= tableCount && target == null; i++)
                {
                    object table = Get(tables, "Item", i);
                    if (ToInt(Get(table, "NestingLevel")) != 1) continue;
                    top++;
                    if (top == where.Table) target = table;
                }

                if (target == null)
                {
                    result.Message = "в файле Word таблиц верхнего уровня: " + top.ToString(CultureInfo.InvariantCulture) +
                                     ", таблицы " + where.Table.ToString(CultureInfo.InvariantCulture) +
                                     " нет. Страницу не определяю; проверьте файл вручную: " + where.Describe() + ".";
                    return result;
                }

                // Word refuses single rows (Rows.Item) of a table with vertically merged cells, so the cells are read from
                // the table's own cell collection, keeping only the cells that start in the wanted row, in document order.
                // The Word column index and the w:tc position are NOT assumed to match: the cell is confirmed by its text.
                object region = target;
                if (where.Row > 0)
                {
                    List<object> rowCells = CellsOfRow(target, where.Row);
                    if (rowCells.Count == 0)
                    {
                        result.Message = "в таблице " + where.Table.ToString(CultureInfo.InvariantCulture) + " Word не находит строки " +
                                         where.Row.ToString(CultureInfo.InvariantCulture) + " (ячеек, начинающихся в ней, нет). " +
                                         "Страницу не определяю. Найдите вручную: " + where.Describe() + ".";
                        return result;
                    }

                    StringBuilder rowText = new StringBuilder();
                    for (int i = 0; i < rowCells.Count; i++) rowText.Append(Norm(TextOf(rowCells[i])));
                    if (where.RowLabel.Length > 0 && rowText.ToString().IndexOf(Norm(where.RowLabel), StringComparison.Ordinal) < 0)
                    {
                        result.Message = "подпись строки в Word не совпала с отчётом, страницу не определяю. " +
                                         "Ищите по тексту (Ctrl+F): «" + where.RowLabel + "».";
                        return result;
                    }

                    region = rowCells[0];
                    if (where.Cell > 0)
                    {
                        string want = Norm(where.Raw);
                        if (want.Length == 0)
                        {
                            result.Message = "ячейка без цифр или пустая, по её тексту страницу не определяю. " +
                                             "Ищите строку по подписи (Ctrl+F): «" + where.RowLabel + "».";
                            return result;
                        }

                        object found = null;
                        int hits = 0;
                        for (int i = 0; i < rowCells.Count; i++)
                        {
                            if (Norm(TextOf(rowCells[i])) != want) continue;
                            found = rowCells[i];
                            hits++;
                        }
                        if (hits != 1)
                        {
                            result.Message = (hits == 0
                                ? "текст ячейки «" + where.Raw + "» в строке Word не найден"
                                : "текст ячейки «" + where.Raw + "» в строке Word встречается " + hits.ToString(CultureInfo.InvariantCulture) + " раз") +
                                ", страницу не определяю. Ищите по подписи строки (Ctrl+F): «" + where.RowLabel + "».";
                            return result;
                        }
                        region = found;
                    }
                }

                // The page of the start of the place. Selecting it lets the operator see the place in Word.
                object range = Get(region, "Range");
                object start = Get(range, "Start");
                object at = Invoke(doc, "Range", new object[] { start, start }, null);
                int page = ToInt(Get(at, "Information", WdActiveEndPageNumber));
                try { Invoke(range, "Select", new object[0], null); }
                catch (Exception) { }

                if (page <= 0)
                {
                    result.Message = "Word не вернул страницу для этого места. Найдите вручную: " + where.Describe() + ".";
                    return result;
                }

                result.Page = page;
                result.Message = "Страница " + page.ToString(CultureInfo.InvariantCulture) +
                                 " (по данным Word, файл открыт только для чтения): " + where.Describe() + ".";
                return result;
            }
            catch (Exception ex)
            {
                result.Page = 0;
                result.Message = "Word не смог проверить место в файле (" + Explain(ex) + "). Страницу не определяю. " +
                                 "Найдите вручную: " + where.Describe() + ".";
                return result;
            }
            finally
            {
                // Word itself stays open for the operator; only our wrappers are released.
                ReleaseCom(docs);
                ReleaseCom(app);
            }
        }

        /// <summary>
        /// The cells of the table that start in the given physical row, in document order. Nested tables are skipped.
        /// Works where Rows.Item does not (vertically merged cells).
        /// </summary>
        private static List<object> CellsOfRow(object table, int row)
        {
            List<object> list = new List<object>();
            object cells = Get(Get(table, "Range"), "Cells");
            int count = ToInt(Get(cells, "Count"));
            for (int i = 1; i <= count; i++)
            {
                object cell = Get(cells, "Item", i);
                if (ToInt(Get(cell, "NestingLevel")) != 1) continue;
                if (ToInt(Get(cell, "RowIndex")) == row) list.Add(cell);
            }
            return list;
        }

        private static string TextOf(object item)
        {
            return Convert.ToString(Get(Get(item, "Range"), "Text"), CultureInfo.InvariantCulture) ?? string.Empty;
        }

        /// <summary>Letters and digits only, lower case: spaces, marks and cell ends do not take part in the check.</summary>
        private static string Norm(string text)
        {
            StringBuilder sb = new StringBuilder();
            if (text == null) return string.Empty;
            for (int i = 0; i < text.Length; i++)
            {
                if (char.IsLetterOrDigit(text[i])) sb.Append(char.ToLowerInvariant(text[i]));
            }
            return sb.ToString();
        }

        private static int ToInt(object value)
        {
            return Convert.ToInt32(value, CultureInfo.InvariantCulture);
        }

        private static object Get(object target, string name, params object[] args)
        {
            return target.GetType().InvokeMember(name, Call, null, target, args, CultureInfo.InvariantCulture);
        }

        private static object Invoke(object target, string name, object[] args, string[] names)
        {
            return target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args, null,
                                                 CultureInfo.InvariantCulture, names);
        }

        private static void SetProperty(object target, string name, object value)
        {
            target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new object[] { value },
                                          CultureInfo.InvariantCulture);
        }

        private static void ReleaseCom(object obj)
        {
            if (obj == null) return;
            try
            {
                if (Marshal.IsComObject(obj)) Marshal.ReleaseComObject(obj);
            }
            catch (Exception) { }
        }

        private static string Explain(Exception ex)
        {
            Exception inner = ex;
            while (inner is TargetInvocationException && inner.InnerException != null) inner = inner.InnerException;
            string text = inner.Message ?? string.Empty;
            return text.Length == 0 ? inner.GetType().Name : text.Trim();
        }
    }
}
