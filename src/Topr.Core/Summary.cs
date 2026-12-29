using System;
using System.Collections.Generic;
using System.Text;

namespace Topr.Core
{
    /// <summary>'+' marking used by section 3.2. Kept deliberately literal and auditable.</summary>
    public static class FlagMark
    {
        public const string Plus = "+";

        public static bool IsPlus(string value)
        {
            return TextNorm.Clean(value) == Plus;
        }

        /// <summary>Anything that looks like a tick but is not the canonical '+'. Needs the operator.</summary>
        public static bool LooksLikeMark(string value)
        {
            string v = TextNorm.Clean(value);
            if (v.Length == 0) return false;
            if (v == Plus) return true;
            string lower = v.ToLowerInvariant();
            return lower == "v" || lower == "х" || lower == "x" || lower == "да" || lower == "1" ||
                   lower == "есть" || lower == "галочка";
        }
    }

    public sealed class ZoneValue
    {
        public string Zone = string.Empty;
        public string Version = string.Empty;
        public string File = string.Empty;
        public string ShaShort = string.Empty;
        public ValueState State = ValueState.Empty;
        public long Number;
        public string Raw = string.Empty;
        public string Note = string.Empty;
    }

    /// <summary>One position of the canonical form, aggregated over the accepted zones.</summary>
    public sealed class FieldAggregate
    {
        public string TableKey = string.Empty;
        public string Block = string.Empty;
        public string RowKey = string.Empty;
        public string RowDisplay = string.Empty;
        public string ColumnKey = string.Empty;
        public string ColumnDisplay = string.Empty;
        public string FieldKey = string.Empty;
        public bool StructuralNa;
        public string NaReason = string.Empty;
        public int PositionCount = 1;

        public readonly List<ZoneValue> Values = new List<ZoneValue>();

        public long Sum;
        public int Included;
        public int Zeros;
        public int Empties;
        public int Na;
        public int Isolated;
        public int Skipped;
        public int Excluded;

        /// <summary>
        /// The position has a total: a number in some zone, or recognised empty cells (they count as 0 by default).
        /// With no number and no empty cell, or with an isolated or excluded value, the total stays empty.
        /// </summary>
        public bool HasSum
        {
            get { return Included > 0 || (Empties > 0 && Isolated == 0 && Excluded == 0); }
        }

        public string RowPath
        {
            get { return string.IsNullOrEmpty(Block) ? RowDisplay : Block + " > " + RowDisplay; }
        }
    }

    public sealed class AcceptedZone
    {
        public string Zone = string.Empty;
        public string Version = string.Empty;
        public string FilePath = string.Empty;
        public ZoneReading Reading;
    }

    /// <summary>
    /// The pilot summary. It is ALWAYS a test summary: there is no approved additivity map,
    /// so sums over matching quantitative fields are marked as test-only everywhere.
    /// </summary>
    /// <summary>One theme of section 3.2 from one accepted source, with the «+» categories of its row.</summary>
    public sealed class ThemeEntry
    {
        public string Zone = string.Empty;
        /// <summary>Who the theme comes from, for the red label in the Word copy (see ThemeSource.For).</summary>
        public string SourceLabel = string.Empty;
        public string Version = string.Empty;
        public string File = string.Empty;
        public string ShaShort = string.Empty;
        public int Row;
        public string Title = string.Empty;
        public string TitleRaw = string.Empty;
        public readonly List<string> CategoryKeys = new List<string>();
        public readonly List<string> Categories = new List<string>();
    }

    public sealed class PilotSummary
    {
        public string Period = string.Empty;
        public string TemplatePath = string.Empty;
        public string TemplateSha = string.Empty;
        public string TemplateSignature = string.Empty;
        public DateTime CreatedLocal = DateTime.Now;

        public readonly List<FieldAggregate> Fields = new List<FieldAggregate>();
        public readonly List<AcceptedZone> Zones = new List<AcceptedZone>();

        /// <summary>
        /// Section 3.2 themes: one entry per source and theme, in the order of the accepted zones and of their rows.
        /// Not deduplicated: the same theme from two sources is two lines, each with its own file.
        /// </summary>
        public readonly List<ThemeEntry> Themes = new List<ThemeEntry>();
        public readonly IssueList Issues = new IssueList();

        public int PositionsTotal;
        public int SummablePositions;
        public int NaPositions;

        /// <summary>Summable positions where at least one accepted zone left the cell empty (not counted as zero).</summary>
        public int EmptyPositions;

        /// <summary>Summable positions with no value in any accepted zone: the total stays empty.</summary>
        public int NoValuePositions;

        /// <summary>Summable positions where some zone holds only a digit-free mark («/»): skipped, never zero.
        /// Listed in the protocol; by itself it does not make the summary incomplete.</summary>
        public int SkippedPositions;

        /// <summary>
        /// Isolated numbers (outside every graph of the blank) that the operator excluded field by field.
        /// Each one makes the summary incomplete and is listed in the protocol. Never assigned to a graph.
        /// </summary>
        public readonly List<IsolatedCell> ExcludedIsolated = new List<IsolatedCell>();

        /// <summary>
        /// True when some summable position has no total, or a field was excluded. Empty recognised cells count as 0
        /// and a skipped digit-free mark does not count, so neither makes the summary incomplete by itself.
        /// </summary>
        public bool Incomplete
        {
            get { return NoValuePositions > 0 || ExcludedIsolated.Count > 0; }
        }

        public const bool AdditivityApproved = false;

        public string MarkerLine
        {
            get
            {
                string head = Incomplete
                    ? "ТЕСТОВЫЙ СВОД (пилот, НЕПОЛНЫЙ): есть позиции без значения или исключённые поля; протокол — отдельный файл."
                    : "ТЕСТОВЫЙ СВОД (пилот): карта аддитивности не утверждена, официальным отчётом не является.";
                return head +
                       " Период: " + (Period.Length == 0 ? "не указан" : Period) +
                       "; принятых зон: " + Zones.Count + "; создан: " + CreatedLocal.ToString("yyyy-MM-dd HH:mm");
            }
        }

        public int FieldsWithSum
        {
            get
            {
                int n = 0;
                for (int i = 0; i < Fields.Count; i++) if (Fields[i].HasSum) n++;
                return n;
            }
        }

        public string Describe()
        {
            StringBuilder sb = new StringBuilder();
            sb.Append("Принятых зон: ").Append(Zones.Count);
            sb.Append("; позиций в бланке: ").Append(PositionsTotal);
            sb.Append(" (счётных ").Append(SummablePositions);
            sb.Append(", структурно объединённых ").Append(NaPositions).Append(")");
            sb.Append("; позиций с данными: ").Append(FieldsWithSum);
            sb.Append(" из ").Append(SummablePositions);
            sb.Append("; тем раздела 3.2 перенесено: ").Append(Themes.Count);
            return sb.ToString();
        }
    }

    public static class SummaryEngine
    {
        public static PilotSummary Build(TemplateModel template, IList<AcceptedZone> zones, string period)
        {
            PilotSummary summary = new PilotSummary();
            summary.Period = period ?? string.Empty;
            summary.TemplatePath = template == null ? string.Empty : template.Path;
            summary.TemplateSha = template == null ? string.Empty : template.Sha256;
            summary.TemplateSignature = template == null ? string.Empty : template.Signature;

            if (template == null || !template.IsValid)
            {
                summary.Issues.Add(Severity.Error, "template-invalid",
                    "свод не построен: шаблон не загружен или не прошёл проверку", string.Empty);
                return summary;
            }
            if (zones == null || zones.Count == 0)
            {
                summary.Issues.Add(Severity.Error, "no-zones", "свод не построен: нет принятых зон", string.Empty);
                return summary;
            }

            for (int i = 0; i < zones.Count; i++) summary.Zones.Add(zones[i]);

            for (int z = 0; z < zones.Count; z++)
            {
                AcceptedZone zone = zones[z];
                if (zone == null || zone.Reading == null) continue;

                for (int t = 0; t < zone.Reading.Themes.Count; t++)
                {
                    ThemeRowReading theme = zone.Reading.Themes[t];
                    ThemeEntry entry = new ThemeEntry();
                    entry.Zone = zone.Zone;
                    entry.Version = zone.Version;
                    entry.File = zone.Reading.FileName;
                    entry.SourceLabel = ThemeSource.For(zone.Reading.FileName, zone.Reading.HeaderSigner);
                    entry.ShaShort = Hashing.Short(zone.Reading.Sha256, 8);
                    entry.Row = theme.Row;
                    entry.Title = theme.Title;
                    entry.TitleRaw = theme.TitleRaw;
                    entry.CategoryKeys.AddRange(theme.CategoryKeys);
                    entry.Categories.AddRange(theme.Categories);
                    summary.Themes.Add(entry);
                }
            }

            List<TableModel> numeric = template.NumericTables;
            for (int t = 0; t < numeric.Count; t++)
            {
                TableModel table = numeric[t];
                for (int r = 0; r < table.Rows.Count; r++)
                {
                    RowModel row = table.Rows[r];
                    for (int c = 0; c < row.Cells.Count; c++)
                    {
                        CellModel cell = row.Cells[c];
                        FieldAggregate field = new FieldAggregate();
                        field.TableKey = table.TableKey;
                        field.Block = row.Block;
                        field.RowKey = row.Key;
                        field.RowDisplay = row.DisplayPath;
                        field.ColumnKey = cell.ColumnKey;
                        field.ColumnDisplay = cell.ColumnDisplay;
                        field.FieldKey = cell.FieldKey;
                        field.StructuralNa = cell.StructuralNa;
                        field.NaReason = cell.NaReason;
                        field.PositionCount = cell.Columns.Count;
                        summary.Fields.Add(field);

                        summary.PositionsTotal += cell.Columns.Count;
                        if (cell.StructuralNa) summary.NaPositions += cell.Columns.Count;
                        else summary.SummablePositions += cell.Columns.Count;
                    }
                }
            }

            for (int i = 0; i < zones.Count; i++)
            {
                AcceptedZone zone = zones[i];
                if (zone == null || zone.Reading == null) continue;

                for (int f = 0; f < summary.Fields.Count; f++)
                {
                    FieldAggregate field = summary.Fields[f];
                    CellReading reading = zone.Reading.FindReading(field.FieldKey);

                    ZoneValue value = new ZoneValue();
                    value.Zone = zone.Zone;
                    value.Version = zone.Version;
                    value.File = zone.FilePath;
                    value.ShaShort = Hashing.Short(zone.Reading.Sha256, 8);

                    if (reading == null)
                    {
                        value.State = ValueState.Unmapped;
                        value.Note = "позиция не прочитана";
                        field.Isolated++;
                        field.Values.Add(value);
                        continue;
                    }

                    value.State = reading.State;
                    value.Number = reading.Number;
                    value.Raw = reading.Raw;
                    value.Note = reading.Note;

                    switch (reading.State)
                    {
                        case ValueState.Number:
                        case ValueState.Zero:
                            field.Sum += reading.Number;
                            field.Included++;
                            if (reading.State == ValueState.Zero) field.Zeros++;
                            break;
                        case ValueState.Empty:
                            field.Empties++;
                            break;
                        case ValueState.StructuralNa:
                            field.Na++;
                            break;
                        case ValueState.SkippedText:
                            field.Skipped++;
                            break;
                        case ValueState.Excluded:
                            field.Excluded++;
                            break;
                        default:
                            field.Isolated++;
                            break;
                    }
                    field.Values.Add(value);
                }
            }

            int isolatedOnly = 0;
            int zeroFromEmpty = 0;
            for (int f = 0; f < summary.Fields.Count; f++)
            {
                FieldAggregate field = summary.Fields[f];
                if (field.StructuralNa) continue;
                if (field.Empties > 0) summary.EmptyPositions += field.PositionCount;
                if (field.Skipped > 0) summary.SkippedPositions += field.PositionCount;
                if (!field.HasSum)
                {
                    // No number and no empty cell: the total stays empty. Nothing is invented as zero.
                    summary.NoValuePositions += field.PositionCount;
                    if (field.Isolated > 0) isolatedOnly++;
                }
                else if (field.Included == 0)
                {
                    zeroFromEmpty++;
                }
            }

            if (summary.Incomplete)
            {
                summary.Issues.Add(Severity.Warning, "summary-incomplete",
                    "свод НЕПОЛНЫЙ: позиций без значения (нет ни числа, ни пустой ячейки; ноль не подставлен) — " +
                    summary.NoValuePositions + "; исключённых полей — " + summary.ExcludedIsolated.Count +
                    ". Подробности — в протоколе.", string.Empty);
            }

            if (isolatedOnly > 0)
            {
                summary.Issues.Add(Severity.Warning, "isolated-values",
                    "у " + isolatedOnly + " позиций(и) есть только изолированные значения (не числа, " +
                    "отсутствующие строки/колонки или другие объединения). Они НЕ суммируются и НЕ заменены нулём: " +
                    "их нужно разобрать в источниках цифр.", string.Empty);
            }

            if (summary.SkippedPositions > 0)
            {
                summary.Issues.Add(Severity.Info, "skipped-marks",
                    "у " + summary.SkippedPositions + " позиций(и) стоит нецифровая отметка («/», «abc»): она не ноль и не дробь, " +
                    "в сумму не входит; сырой текст — в протоколе (SKIPPED). Из-за неё свод не помечается неполным.", string.Empty);
            }

            if (zeroFromEmpty > 0)
            {
                summary.Issues.Add(Severity.Info, "empty-as-zero",
                    "у " + zeroFromEmpty + " позиций(и) все принятые зоны оставили ячейку пустой: в своде 0 " +
                    "(пустая ячейка принята как 0; перечислена в протоколе как EMPTY).", string.Empty);
            }

            summary.Issues.Add(Severity.Warning, "test-summary",
                "это ТЕСТОВЫЙ свод: утверждённой карты аддитивности нет, суммы по совпадающим полям " +
                "не являются официальными показателями", string.Empty);

            return summary;
        }

        /// <summary>Fields that carry data in at least one zone, for the export and for the protocol.</summary>
        public static List<FieldAggregate> WithData(PilotSummary summary)
        {
            List<FieldAggregate> list = new List<FieldAggregate>();
            for (int i = 0; i < summary.Fields.Count; i++)
            {
                if (summary.Fields[i].HasSum) list.Add(summary.Fields[i]);
            }
            return list;
        }
    }
}
