using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace Topr.Core
{
    /// <summary>
    /// Optional human/Excel readable protocol. One file, one record type per line, semicolon
    /// separated (Russian Excel default), UTF-8 with BOM. Every value is escaped so that text
    /// from a document can never turn into a formula.
    /// </summary>
    public static class CsvProtocol
    {
        public const char Delimiter = ';';

        public static bool Write(string path, PilotSummary summary, ReportSet set, out string error)
        {
            error = null;
            try
            {
                StringBuilder sb = new StringBuilder();
                sb.AppendLine(string.Join(Delimiter.ToString(), new string[]
                {
                    "record", "period", "zone", "version", "table", "block", "row", "column",
                    "state", "raw", "value", "sum", "included", "zeros", "empties", "na",
                    "isolated", "file", "sha8", "note"
                }));

                sb.AppendLine(Row("MARKER", "", "", "", "", "", "", "", "", "", "", "",
                                  "", "", "", "", "", "", "", summary.MarkerLine));
                sb.AppendLine(Row("SUMMARY", "", "", "", "", "", "", "", "", "", "",
                                  "", "", "", "", "", "", "", "", summary.Describe().Replace("\r", " ").Replace("\n", " ")));
                sb.AppendLine(Row("TEMPLATE", summary.Period, "", "", "", "", "", "", "", "", "",
                                  "", "", "", "", "", "", "", Hashing.Short(summary.TemplateSha, 12),
                                  summary.TemplatePath));

                for (int i = 0; i < set.Slots.Count; i++)
                {
                    ZoneSlot slot = set.Slots[i];
                    sb.AppendLine(Row("ZONE", summary.Period, slot.Zone, slot.Version, "", "", "", "",
                                      slot.Accepted ? "принят" : "не принят", "", "",
                                      "", "", "", "", "", "",
                                      slot.FileName, Hashing.Short(slot.Sha256, 8), slot.StatusText));
                }

                for (int i = 0; i < summary.Fields.Count; i++)
                {
                    FieldAggregate f = summary.Fields[i];
                    if (!f.HasSum && f.StructuralNa) continue; // pure structural positions are summarised below
                    sb.AppendLine(Row("FIELD", summary.Period, "", "", f.TableKey, f.Block, f.RowDisplay,
                                      f.ColumnDisplay, f.StructuralNa ? "структурно неприменимо" : "счётное",
                                      "", "", f.Sum.ToString(CultureInfo.InvariantCulture),
                                      f.Included.ToString(CultureInfo.InvariantCulture),
                                      f.Zeros.ToString(CultureInfo.InvariantCulture),
                                      f.Empties.ToString(CultureInfo.InvariantCulture),
                                      f.Na.ToString(CultureInfo.InvariantCulture),
                                      f.Isolated.ToString(CultureInfo.InvariantCulture),
                                      "", "", f.NaReason));
                }

                // Numbers beyond the signed grid of a section band: ignored, listed with file, row and raw text. No sum.
                for (int i = 0; i < set.Slots.Count; i++)
                {
                    ZoneSlot slot = set.Slots[i];
                    if (slot.Reading == null) continue;
                    for (int t = 0; t < slot.Reading.IgnoredTrailers.Count; t++)
                    {
                        IgnoredTrailer item = slot.Reading.IgnoredTrailers[t];
                        sb.AppendLine(Row("IGNORED", summary.Period, slot.Zone, slot.Version, item.TableKey, "",
                                          item.RowDisplay, "гр. " + (item.Column + 1).ToString(CultureInfo.InvariantCulture),
                                          "вне таблицы: проигнорировано", item.Raw,
                                          "", "", "", "", "", "", "", item.FileName, Hashing.Short(slot.Sha256, 8),
                                          "дефект разметки: число за пределом подписанной сетки после полноширинной секционной полосы; в сумму не входит (не ноль)"));
                    }
                }

                // Every digit-free mark is listed with its exact raw text: it is skipped, never a zero.
                for (int i = 0; i < summary.Fields.Count; i++)
                {
                    FieldAggregate f = summary.Fields[i];
                    for (int v = 0; v < f.Values.Count; v++)
                    {
                        ZoneValue value = f.Values[v];
                        if (value.State != ValueState.SkippedText) continue;
                        sb.AppendLine(Row("SKIPPED", summary.Period, value.Zone, value.Version, f.TableKey, f.Block,
                                          f.RowDisplay, f.ColumnDisplay, "пропущено", value.Raw,
                                          "", "", "", "", "", "", "", value.File, value.ShaShort,
                                          "в числовой ячейке нет цифр: не ноль и не дробь; в сумму не входит"));
                    }
                }

                // Every recognised empty cell is listed: it counts as 0 in the sum, and it is not an explicit «0» from the report.
                for (int i = 0; i < summary.Fields.Count; i++)
                {
                    FieldAggregate f = summary.Fields[i];
                    if (f.StructuralNa) continue;
                    for (int v = 0; v < f.Values.Count; v++)
                    {
                        ZoneValue value = f.Values[v];
                        if (value.State != ValueState.Empty) continue;
                        sb.AppendLine(Row("EMPTY", summary.Period, value.Zone, value.Version, f.TableKey, f.Block,
                                          f.RowDisplay, f.ColumnDisplay, "пусто: принято как 0", "",
                                          "", "", "", "", "", "", "", value.File, value.ShaShort,
                                          "пустая ячейка в сумме 0; явного нуля в отчёте нет"));
                    }
                }

                for (int t = 0; t < summary.Themes.Count; t++)
                {
                    ThemeEntry theme = summary.Themes[t];
                    string marks = theme.Categories.Count == 0
                        ? "без отметок «+»: строка сохранена"
                        : "отметки «+»: " + string.Join("; ", theme.Categories.ToArray());
                    sb.AppendLine(Row("THEME", summary.Period, theme.Zone, theme.Version, "T6", "", theme.Title,
                                      string.Join("; ", theme.Categories.ToArray()), "перенесено", theme.TitleRaw,
                                      "", "", "", "", "", "", "",
                                      theme.File, theme.ShaShort,
                                      "раздел 3.2, строка " + theme.Row.ToString() + "; " + marks));
                }

                List<Issue> all = new List<Issue>();
                for (int i = 0; i < summary.Issues.Count; i++) all.Add(summary.Issues[i]);
                for (int i = 0; i < set.ScanIssues.Count; i++) all.Add(set.ScanIssues[i]);
                for (int s = 0; s < set.Slots.Count; s++)
                {
                    ZoneReading r = set.Slots[s].Reading;
                    if (r == null) continue;
                    for (int i = 0; i < r.Issues.Count; i++) all.Add(r.Issues[i]);
                }

                for (int i = 0; i < all.Count; i++)
                {
                    Issue issue = all[i];
                    sb.AppendLine(Row("ISSUE", summary.Period, "", "", "", "", "", "", issue.Severity.ToString(),
                                      "", "", "", "", "", "", "", "", "", "", issue.Code + " " +
                                      issue.Message + (issue.Where.Length > 0 ? " @" + issue.Where : string.Empty)));
                }

                for (int i = 0; i < summary.ExcludedIsolated.Count; i++)
                {
                    IsolatedCell item = summary.ExcludedIsolated[i];
                    sb.AppendLine(Row("ISOLATED", summary.Period, "", "", item.TableKey, "", item.RowDisplay,
                                      item.Column.ToString(CultureInfo.InvariantCulture), "EXCLUDED", item.Raw,
                                      "", "", "", "", "", "", "", item.FileName, "",
                                      "исключено по явному подтверждению поля (не ноль и не дробь; значение не присвоено графе); свод НЕПОЛНЫЙ"));
                }

                File.WriteAllText(path, sb.ToString(), new UTF8Encoding(true));
                return true;
            }
            catch (Exception ex)
            {
                error = ex.GetType().Name + ": " + ex.Message;
                return false;
            }
        }

        private static string Row(params string[] fields)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < fields.Length; i++)
            {
                if (i > 0) sb.Append(Delimiter);
                sb.Append(Escape(fields[i]));
            }
            return sb.ToString();
        }

        /// <summary>Quotes, removes CR/LF and neutralises spreadsheet formula injection.</summary>
        public static string Escape(string value)
        {
            string v = value ?? string.Empty;
            v = v.Replace('\r', ' ').Replace('\n', ' ');

            if (v.Length > 0)
            {
                char first = v[0];
                if (first == '=' || first == '+' || first == '-' || first == '@' || first == '\t')
                {
                    v = "'" + v;
                }
            }

            if (v.IndexOf(Delimiter) >= 0 || v.IndexOf('"') >= 0)
            {
                v = "\"" + v.Replace("\"", "\"\"") + "\"";
            }
            return v;
        }
    }
}
