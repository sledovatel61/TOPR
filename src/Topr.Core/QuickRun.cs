using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace Topr.Core
{
    /// <summary>What the simple screen gives to the scenario: blank, folder of reports, folder of results, period.</summary>
    public sealed class QuickRunRequest
    {
        public string TemplatePath = string.Empty;
        public string InputFolder = string.Empty;
        public string OutputFolder = string.Empty;
        public string PeriodLabel = string.Empty;

        /// <summary>
        /// The one explicit choice: build a TEST summary from the filled cells. Empty cells are then NOT zero:
        /// they are left out, the summary is marked incomplete and a protocol is written next to it.
        /// Off by default: an empty cell blocks the summary. Unknown or non-numeric values always block.
        /// </summary>
        public bool FilledCellsOnly;

        /// <summary>
        /// Fields the operator confirmed as excluded, one field at a time: an isolated number (IsolatedCell.Signature)
        /// or an unknown non-number in a graph (CellReading.FieldKey, via --exclude-field).
        /// Every other isolated number blocks the summary. An excluded field makes the summary incomplete and
        /// is written to the protocol. Nothing is excluded by default, and no whole file is excluded at once.
        /// </summary>
        public readonly HashSet<string> ExcludedIsolated = new HashSet<string>(StringComparer.Ordinal);
    }

    /// <summary>One thing that blocks the summary: which file, what is wrong, what to do about it.</summary>
    public sealed class QuickProblem
    {
        /// <summary>File name, or empty when the problem concerns the folder or the blank.</summary>
        public string FileName = string.Empty;
        public string Problem = string.Empty;
        public string Action = string.Empty;

        /// <summary>
        /// Where it is in the file, as Word counts it (table, physical row, cell, raw text). Null when the reader knows no
        /// place: a file-level problem, or a missing item whose coordinate would have to be invented.
        /// </summary>
        public SourceRef Where;
    }

    /// <summary>One report that went into the summary, with the label it is shown under.</summary>
    public sealed class QuickSource
    {
        public string FileName = string.Empty;
        public string Label = string.Empty;
        public bool ZoneRecognised;
    }

    public sealed class QuickRunResult
    {
        public bool Built;
        public string OutputPath = string.Empty;
        public string ProtocolPath = string.Empty;
        public int FilesFound;
        public readonly List<QuickSource> Sources = new List<QuickSource>();
        public readonly List<QuickProblem> Problems = new List<QuickProblem>();
        public string StatusLine = string.Empty;

        /// <summary>Isolated numbers excluded by explicit confirmation of their field (for the protocol).</summary>
        public readonly List<IsolatedCell> ExcludedIsolated = new List<IsolatedCell>();

        /// <summary>
        /// Isolated numbers that block the summary and wait for the operator's confirmation of their exact field.
        /// Only these may be excluded; nothing is excluded by default.
        /// </summary>
        public readonly List<IsolatedCell> BlockingIsolated = new List<IsolatedCell>();

        /// <summary>True when something other than an unconfirmed isolated number blocks the summary.</summary>
        public bool HasOtherBlocks;
    }

    /// <summary>
    /// The simple scenario in one function: scan the folder again, include every report that is
    /// unambiguous and readable, and either write the summary to a NEW file or return the full list of
    /// blocking problems. Nothing is included silently: one problem blocks the whole summary.
    /// </summary>
    public static class QuickRun
    {
        /// <summary>Cell problems listed per file; the rest are counted, not listed.</summary>
        public const int MaxCellProblemsPerFile = 10;

        private static readonly Regex ZoneRegex = new Regex(@"(?<![\p{L}\d])(ЗОНА|ZONE)\s*(\d{1,3})(?!\d)", RegexOptions.CultureInvariant);

        public static QuickRunResult Run(QuickRunRequest request)
        {
            QuickRunResult result = new QuickRunResult();
            if (request == null)
            {
                Block(result, string.Empty, "не заданы параметры запуска", "перезапустите программу");
                return Finish(result);
            }

            // 1. The blank.
            if (string.IsNullOrEmpty(request.TemplatePath) || !File.Exists(request.TemplatePath))
            {
                Block(result, string.Empty, "бланк не найден: " + (request.TemplatePath ?? string.Empty),
                      "положите TOPR-template-zero.docx рядом с программой или выберите файл бланка");
                return Finish(result);
            }

            TemplateModel template = TemplateExtractor.Extract(request.TemplatePath);
            if (template == null || !template.IsValid)
            {
                int errors = 0;
                if (template != null)
                {
                    for (int i = 0; i < template.Issues.Count; i++)
                    {
                        if (template.Issues[i].Severity != Severity.Error) continue;
                        errors++;
                        Block(result, Path.GetFileName(request.TemplatePath), template.Issues[i].Message,
                              "используйте актуальный бланк TOPR-template-zero.docx");
                    }
                }
                if (errors == 0)
                {
                    Block(result, Path.GetFileName(request.TemplatePath), "бланк не читается как шаблон ТОПР",
                          "используйте актуальный бланк TOPR-template-zero.docx");
                }
                return Finish(result);
            }

            // 2. The folder of reports.
            if (string.IsNullOrEmpty(request.InputFolder) || !Directory.Exists(request.InputFolder))
            {
                Block(result, string.Empty, "папка отчётов не найдена: " + (request.InputFolder ?? string.Empty),
                      "откройте папку отчётов кнопкой или выберите другую папку");
                return Finish(result);
            }

            // 3. Scan again: a summary never uses a stale list.
            ReportSet set = new ReportSet();
            set.Scan(request.InputFolder, template, null);
            for (int i = 0; i < set.ScanIssues.Count; i++)
            {
                Issue issue = set.ScanIssues[i];
                if (issue.Code == "no-files")
                {
                    Block(result, string.Empty, "в папке нет отчётов (.docx)",
                          "положите отчёты в папку и нажмите «Свести отчёт» снова");
                }
                else if (issue.Severity == Severity.Error || issue.Severity == Severity.Warning)
                {
                    Block(result, string.Empty, issue.Message, "проверьте папку отчётов и повторите");
                }
            }
            result.FilesFound = set.Slots.Count;
            if (set.Slots.Count == 0) return Finish(result);

            // 4. Each report on its own: readable, complete, every value a whole number.
            for (int i = 0; i < set.Slots.Count; i++)
            {
                ZoneSlot slot = set.Slots[i];
                if (!string.IsNullOrEmpty(template.Sha256) && string.Equals(slot.Sha256, template.Sha256, StringComparison.Ordinal))
                {
                    Block(result, slot.FileName, "это пустой бланк, а не отчёт",
                          "уберите файл из папки отчётов");
                    continue;
                }
                CheckReport(slot, result, request.FilledCellsOnly, request.ExcludedIsolated);
            }

            // 5. Same content twice, or two different files for one explicit zone: never choose silently.
            Dictionary<string, List<ZoneSlot>> byHash = new Dictionary<string, List<ZoneSlot>>();
            Dictionary<string, List<ZoneSlot>> byZone = new Dictionary<string, List<ZoneSlot>>();
            for (int i = 0; i < set.Slots.Count; i++)
            {
                ZoneSlot slot = set.Slots[i];
                if (!string.IsNullOrEmpty(slot.Sha256)) AddTo(byHash, slot.Sha256, slot);
                int zone = ZoneNumberFromFileName(slot.FileName);
                if (zone >= 0) AddTo(byZone, zone.ToString(CultureInfo.InvariantCulture), slot);
            }

            foreach (KeyValuePair<string, List<ZoneSlot>> kv in byHash)
            {
                if (kv.Value.Count < 2) continue;
                Block(result, JoinNames(kv.Value), "одинаковое содержимое у нескольких файлов",
                      "оставьте один файл, остальные уберите из папки отчётов");
            }

            foreach (KeyValuePair<string, List<ZoneSlot>> kv in byZone)
            {
                if (kv.Value.Count < 2) continue;
                if (AllSameHash(kv.Value)) continue;   // already reported as identical content
                Block(result, JoinNames(kv.Value), "зона " + kv.Key + ": несколько файлов с разным содержимым",
                      "оставьте один файл для этой зоны, остальные уберите из папки отчётов");
            }

            if (result.Problems.Count > 0) return Finish(result);

            // 6. The summary of the accepted reports.
            List<AcceptedZone> zones = new List<AcceptedZone>();
            List<string> protectedPaths = new List<string>();
            protectedPaths.Add(request.TemplatePath);
            for (int i = 0; i < set.Slots.Count; i++)
            {
                ZoneSlot slot = set.Slots[i];
                int zone = ZoneNumberFromFileName(slot.FileName);
                QuickSource source = new QuickSource();
                source.FileName = slot.FileName;
                source.ZoneRecognised = zone >= 0;
                source.Label = zone >= 0 ? ZoneLabel(zone) : FileLabel(slot.FileName);
                result.Sources.Add(source);

                slot.Accepted = true;
                AcceptedZone accepted = new AcceptedZone();
                accepted.Zone = source.Label;
                accepted.FilePath = slot.FilePath;
                accepted.Reading = slot.Reading;
                zones.Add(accepted);
                protectedPaths.Add(slot.FilePath);
            }
            result.Sources.Sort(delegate (QuickSource a, QuickSource b) { return string.Compare(a.Label, b.Label, StringComparison.CurrentCulture); });

            PilotSummary summary = SummaryEngine.Build(template, zones, request.PeriodLabel);
            summary.ExcludedIsolated.AddRange(result.ExcludedIsolated);
            if (summary.ExcludedIsolated.Count > 0)
            {
                summary.Issues.Add(Severity.Warning, "isolated-excluded",
                    "исключено полей по явному подтверждению: " + summary.ExcludedIsolated.Count.ToString(CultureInfo.InvariantCulture) +
                    ". Свод НЕПОЛНЫЙ; значения не присвоены графам; подробности — в протоколе.", string.Empty);
            }
            for (int i = 0; i < summary.Issues.Count; i++)
            {
                Issue issue = summary.Issues[i];
                if (issue.Severity == Severity.Error || IsBlockingWarning(issue.Code))
                {
                    Block(result, string.Empty, issue.Message, "исправьте источники по списку; исходные файлы не изменены");
                }
            }
            if (result.Problems.Count > 0) return Finish(result);

            // 7. Write to a NEW file in the results folder. Never overwrite.
            try
            {
                Directory.CreateDirectory(request.OutputFolder);
            }
            catch (Exception ex)
            {
                Block(result, string.Empty, "не удалось создать папку результатов: " + ex.Message,
                      "выберите другую папку результатов");
                return Finish(result);
            }

            // The protocol is written first: a filled-cells summary is never produced without the protocol
            // that lists its gaps. Both files are new; nothing is overwritten.
            string stamp = DateTime.Now.ToString("yyyy-MM-dd_HH-mm-ss", CultureInfo.InvariantCulture);
            string baseName = "ТОПР_свод_" + SafeFileName(request.PeriodLabel) + "_" + stamp;
            string outPath = UniqueOutputPath(request.OutputFolder, baseName);
            string protocolPath = null;

            // An incomplete summary always comes with its protocol, whatever the mode.
            if (request.FilledCellsOnly || summary.Incomplete || CountIgnored(set) > 0)
            {
                protocolPath = UniqueProtocolPath(request.OutputFolder, baseName);
                string protocolError;
                if (!CsvProtocol.Write(protocolPath, summary, set, out protocolError))
                {
                    Block(result, string.Empty, "не удалось записать протокол: " + protocolError,
                          "выберите другую папку результатов и повторите; свод не создан");
                    return Finish(result);
                }
            }

            ExportResult export = DocxExporter.ExportSummary(request.TemplatePath, summary, outPath, protectedPaths);
            if (!export.Ok)
            {
                if (protocolPath != null) TryDelete(protocolPath);   // no protocol without its summary
                Block(result, string.Empty, "не удалось записать свод: " + export.Error,
                      "выберите другую папку результатов и повторите");
                return Finish(result);
            }

            result.Built = true;
            result.OutputPath = outPath;
            result.ProtocolPath = protocolPath ?? string.Empty;
            result.StatusLine = "Готово: " + zones.Count + " " + ReportWord(zones.Count) + ". ";
            int ignoredTrailers = CountIgnored(set);
            if (ignoredTrailers > 0)
            {
                result.StatusLine += "Вне таблицы проигнорировано: " + ignoredTrailers.ToString(CultureInfo.InvariantCulture) +
                                     " (см. протокол; в сумму не входят). ";
            }
            if (summary.Incomplete)
            {
                result.StatusLine += "Свод НЕПОЛНЫЙ: пустые ячейки не считались нулём (позиций с пустыми: " +
                                     summary.EmptyPositions + "; без значений: " + summary.NoValuePositions +
                                     "; нецифровые отметки (пропущено): " + summary.SkippedPositions +
                                     "). Протокол: " + Path.GetFileName(protocolPath ?? string.Empty) + ".";
            }
            else
            {
                result.StatusLine += "Свод сохранён в папку результатов.";
            }
            return result;
        }

        // ------------------------------------------------------------------ naming and periods

        /// <summary>Zone number recognised in the file name («Зона 1», «зона_01», «ZONE-2 v3»), or -1.</summary>
        public static int ZoneNumberFromFileName(string fileName)
        {
            string name = Path.GetFileNameWithoutExtension(fileName ?? string.Empty);
            name = name.ToUpperInvariant().Replace('Ё', 'Е');
            name = Regex.Replace(name, @"[_\-\.,]+", " ");
            name = Regex.Replace(name, @"\s+", " ").Trim();

            Match match = ZoneRegex.Match(name);
            if (!match.Success) return -1;

            int number;
            if (!int.TryParse(match.Groups[2].Value, NumberStyles.None, CultureInfo.InvariantCulture, out number)) return -1;
            return number;
        }

        public static string ZoneLabel(int zone)
        {
            return "зона " + zone.ToString(CultureInfo.InvariantCulture);
        }

        public static string FileLabel(string fileName)
        {
            return Path.GetFileNameWithoutExtension(fileName ?? string.Empty);
        }

        /// <summary>Half-year label such as «II полугодие 2026».</summary>
        public static string HalfYearLabel(DateTime date)
        {
            string half = date.Month <= 6 ? "I" : "II";
            return half + " полугодие " + date.Year.ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>The half-year before the one that contains the date: «I полугодие 2026» for 29 Dec 2026.</summary>
        public static string PreviousHalfYearLabel(DateTime date)
        {
            DateTime firstOfHalf = date.Month <= 6 ? new DateTime(date.Year, 1, 1) : new DateTime(date.Year, 7, 1);
            return HalfYearLabel(firstOfHalf.AddDays(-1));
        }

        /// <summary>Whole-year label such as «2026 год».</summary>
        public static string YearLabel(DateTime date)
        {
            return date.Year.ToString(CultureInfo.InvariantCulture) + " год";
        }

        /// <summary>
        /// Presets offered on the simple screen, in order: current half-year (default), previous half-year,
        /// current year, previous year. Any other text can still be typed in.
        /// </summary>
        public static List<string> PeriodPresets(DateTime today)
        {
            List<string> presets = new List<string>();
            presets.Add(HalfYearLabel(today));
            presets.Add(PreviousHalfYearLabel(today));
            presets.Add(YearLabel(today));
            presets.Add(YearLabel(today.AddYears(-1)));
            return presets;
        }

        /// <summary>Default folder for reports of one period: %LOCALAPPDATA%\TOPR\Отчёты\&lt;период&gt;.</summary>
        public static string DefaultInputFolder(string periodLabel)
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                                "TOPR", "Отчёты", SafeFileName(periodLabel));
        }

        /// <summary>Default folder for results of one period: Документы\TOPR\Результаты\&lt;период&gt;.</summary>
        public static string DefaultOutputFolder(string periodLabel)
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                                "TOPR", "Результаты", SafeFileName(periodLabel));
        }

        /// <summary>The blank shipped next to the program executable.</summary>
        public static string TemplateNextToProgram()
        {
            return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TOPR-template-zero.docx");
        }

        /// <summary>A file name without characters Windows forbids, and without doubled spaces.</summary>
        public static string SafeFileName(string text)
        {
            StringBuilder sb = new StringBuilder();
            string value = text ?? string.Empty;
            char[] invalid = Path.GetInvalidFileNameChars();
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (Array.IndexOf(invalid, c) >= 0) sb.Append(' ');
                else sb.Append(c);
            }
            string cleaned = Regex.Replace(sb.ToString(), @"\s+", " ").Trim();
            return cleaned.Length == 0 ? "период" : cleaned;
        }

        /// <summary>A path that does not exist yet: name.docx, then name (2).docx, and so on.</summary>
        public static string UniqueOutputPath(string folder, string baseName)
        {
            string candidate = Path.Combine(folder, baseName + ".docx");
            int n = 2;
            while (File.Exists(candidate))
            {
                candidate = Path.Combine(folder, baseName + " (" + n.ToString(CultureInfo.InvariantCulture) + ").docx");
                n++;
            }
            return candidate;
        }

        public static string ReportWord(int count)
        {
            int last = count % 10;
            int lastTwo = count % 100;
            if (last == 1 && lastTwo != 11) return "отчёт";
            if (last >= 2 && last <= 4 && (lastTwo < 12 || lastTwo > 14)) return "отчёта";
            return "отчётов";
        }

        // ------------------------------------------------------------------ one report

        private static void CheckReport(ZoneSlot slot, QuickRunResult result, bool filledCellsOnly, HashSet<string> excludedIsolated)
        {
            ZoneReading reading = slot.Reading;
            if (reading == null || !reading.Readable)
            {
                // The reader's own first error says more than the generic text; keep the generic one as a fallback.
                string detail = null;
                if (reading != null)
                {
                    for (int i = 0; i < reading.Issues.Count && detail == null; i++)
                    {
                        if (reading.Issues[i].Severity == Severity.Error) detail = reading.Issues[i].Message;
                    }
                }
                Block(result, slot.FileName, detail ?? UnreadableProblem(reading), UnreadableAction(reading));
                return;
            }

            // Every error the reader found blocks the report, whatever else is readable (collisions, ambiguity, unknown labels).
            int errors = 0;
            for (int i = 0; i < reading.Issues.Count; i++)
            {
                if (reading.Issues[i].Severity != Severity.Error) continue;
                errors++;
                Block(result, slot.FileName, reading.Issues[i].Message, "исправьте отчёт по сообщению; исходный файл не изменён",
                      reading.Issues[i].Source);
            }
            if (errors > 0) return;

            // A number outside every graph of the blank has no graph: it is never assigned to one. It blocks the
            // summary unless its own field was explicitly confirmed as excluded (the summary is then incomplete).
            int isolatedShown = 0;
            int isolatedHidden = 0;
            for (int i = 0; i < reading.Orphans.Count; i++)
            {
                IsolatedCell item = reading.Orphans[i];
                if (excludedIsolated != null && excludedIsolated.Contains(item.Signature))
                {
                    result.ExcludedIsolated.Add(item);
                    continue;
                }
                if (isolatedShown >= MaxCellProblemsPerFile)
                {
                    isolatedHidden++;
                    result.BlockingIsolated.Add(item);
                    continue;
                }
                BlockIsolated(result, slot.FileName, item,
                      "число вне граф бланка: строка «" + item.RowDisplay + "», значение «" + item.Raw +
                      "» (графа не определена; значение не присвоено ни одной графе)",
                      "подтвердите исключение именно этой позиции в окне «Свести отчёт» (свод станет НЕПОЛНЫМ) " +
                      "или исправьте отчёт");
                isolatedShown++;
            }
            if (isolatedHidden > 0)
            {
                AddNote(result, slot.FileName, "ещё изолированных чисел: " + isolatedHidden.ToString(CultureInfo.InvariantCulture),
                      "исправьте отчёт по списку выше");
            }

            // The structure is listed item by item; nothing hides behind the one generic line.
            bool structureOk = reading.StructureComplete;
            if (!structureOk)
            {
                Block(result, slot.FileName, "структура отличается от бланка: " + StructureDetails(reading),
                      "сохраните отчёт по актуальному бланку TOPR-template-zero.docx, не меняя строки и колонки");
                AddStructureProblems(slot, result, reading);
            }

            int shown = 0;
            int hidden = 0;
            for (int i = 0; i < reading.Cells.Count; i++)
            {
                CellReading cell = reading.Cells[i];
                // Structural states were already listed item by item above, with their diagnosis.
                if (!structureOk && IsStructuralState(cell.State)) continue;
                // Only a whole number, an explicit zero, or a position the form itself merges (n/a) is acceptable.
                // Everything else blocks the summary: no silent partial totals.
                // A digit-free mark («/») is skipped: it is not zero, not a fraction, and does not block (the summary says so).
                if (cell.State == ValueState.Number || cell.State == ValueState.Zero || cell.State == ValueState.StructuralNa ||
                    cell.State == ValueState.SkippedText) continue;
                // A non-number confirmed as UNKNOWN for this exact field: it is neither zero nor a fraction. The field
                // stays empty in the summary, the summary is marked incomplete and the field goes to the protocol.
                if (cell.State == ValueState.InvalidText && excludedIsolated != null && excludedIsolated.Contains(cell.FieldKey))
                {
                    cell.State = ValueState.Empty;
                    cell.Note = "исключено как неизвестное по явному подтверждению поля (не ноль и не дробь)";
                    IsolatedCell excluded = new IsolatedCell();
                    excluded.FileName = slot.FileName;
                    excluded.TableKey = cell.TableKey;
                    excluded.RowKey = cell.RowKey;
                    excluded.RowDisplay = cell.RowDisplay;
                    excluded.Column = cell.GridStart;
                    excluded.Raw = cell.Raw;
                    excluded.Signature = cell.FieldKey;
                    result.ExcludedIsolated.Add(excluded);
                    continue;
                }
                // An empty cell is not zero. In the filled-cells mode it is left out (and marked in the summary);
                // in the strict mode it blocks like any other gap.
                if (cell.State == ValueState.Empty && filledCellsOnly) continue;

                if (shown < MaxCellProblemsPerFile)
                {
                    string where = "ячейка «" + cell.RowDisplay + "» / «" + cell.ColumnDisplay + "»";
                    string what = CellReading.StateToText(cell.State);
                    if (!string.IsNullOrEmpty(cell.Raw)) what += " («" + cell.Raw + "»)";
                    Block(result, slot.FileName, where + ": " + what,
                          cell.State == ValueState.Empty
                              ? "впишите целое число (0, если значения нет) или отметьте «Свести по заполненным ячейкам»"
                              : cell.State == ValueState.InvalidText
                                  ? "исправьте на целое число; если значение неизвестно и не должно учитываться, " +
                                    "исключите именно это поле: --exclude-field \"" + cell.FieldKey + "\" (свод станет НЕПОЛНЫМ)"
                                  : "исправьте на целое неотрицательное число (0 или больше)", cell.Source);
                    shown++;
                }
                else
                {
                    hidden++;
                }
            }
            if (hidden > 0)
            {
                Block(result, slot.FileName, "ещё проблемных ячеек: " + hidden.ToString(CultureInfo.InvariantCulture),
                      "исправьте ячейки по списку выше; все значения — целые числа (0, если значения нет)");
            }

            for (int i = 0; i < reading.Issues.Count; i++)
            {
                Issue issue = reading.Issues[i];
                if (issue.Severity == Severity.Error || IsBlockingWarning(issue.Code))
                {
                    Block(result, slot.FileName, issue.Message, "исправьте отчёт и повторите", issue.Source);
                }
            }
        }

        private static string UnreadableProblem(ZoneReading reading)
        {
            if (reading == null || reading.Format == null) return "файл не прочитан";
            switch (reading.Format.Kind)
            {
                case FormatKind.LegacyDoc: return "старый формат .doc — программа его не читает";
                case FormatKind.Rtf: return "файл RTF, а не .docx";
                case FormatKind.Html:
                case FormatKind.Mht: return "веб-страница, а не документ Word";
                case FormatKind.Empty: return "файл пустой";
                case FormatKind.Docx: return "документ .docx не читается: повреждён или это не отчёт";
                default: return "файл не читается как документ Word";
            }
        }

        private static string UnreadableAction(ZoneReading reading)
        {
            if (reading == null || reading.Format == null) return "проверьте файл и повторите";
            switch (reading.Format.Kind)
            {
                case FormatKind.LegacyDoc:
                case FormatKind.Rtf:
                case FormatKind.Html:
                case FormatKind.Mht:
                    return "откройте файл в Word и сохраните как «Документ Word (*.docx)»";
                case FormatKind.Empty: return "замените файл отчётом";
                case FormatKind.Docx: return "откройте в Word и сохраните заново как .docx; если не открывается, пришлите отчёт заново";
                default: return "проверьте, что файл открывается в Word, и сохраните его как .docx";
            }
        }

        private static bool IsStructuralState(ValueState state)
        {
            return state == ValueState.MissingCell || state == ValueState.MergeMismatch ||
                   state == ValueState.MissingColumn || state == ValueState.MissingRow || state == ValueState.Unmapped;
        }

        /// <summary>
        /// Every structural problem of an incomplete report, one line each (capped per kind), each with its place in the
        /// file where the reader knows one: unmatched rows with their physical row and cells, missing and extra columns
        /// (their table), and each position with its state, raw value and diagnosis. A missing row keeps only its table.
        /// </summary>
        private static void AddStructureProblems(ZoneSlot slot, QuickRunResult result, ZoneReading reading)
        {
            string file = slot.FileName;
            BlockRefs(result, file, reading.UnmatchedSources,
                      "проверьте подпись строки по бланку; значения в ней не читаются");
            BlockRefs(result, file, reading.MissingColumnRefs,
                      "сохраните отчёт по актуальному бланку; колонки не переименовывайте");
            BlockRefs(result, file, reading.ExtraColumnRefs,
                      "удалите лишнюю колонку или сохраните отчёт по актуальному бланку");

            List<SourceRef> rows = new List<SourceRef>();
            HashSet<string> seenRows = new HashSet<string>();
            List<SourceRef> cells = new List<SourceRef>();
            for (int i = 0; i < reading.Cells.Count; i++)
            {
                CellReading cell = reading.Cells[i];
                if (cell.State == ValueState.MissingRow)
                {
                    if (!seenRows.Add(cell.RowKey)) continue;
                    SourceRef row = cell.Source == null ? new SourceRef() : cell.Source.Copy();
                    row.Text = "строка «" + cell.RowDisplay + "» отсутствует в отчёте" +
                               (cell.Note.Length > 0 ? ": " + cell.Note : string.Empty);
                    rows.Add(row);
                    continue;
                }
                if (!IsStructuralState(cell.State)) continue;

                string text = "ячейка «" + cell.RowDisplay + "» / «" + cell.ColumnDisplay + "»: " +
                              CellReading.StateToText(cell.State);
                if (!string.IsNullOrEmpty(cell.Raw)) text += " («" + cell.Raw + "»)";
                if (!string.IsNullOrEmpty(cell.Note)) text += " — " + cell.Note;
                SourceRef position = cell.Source == null ? new SourceRef() : cell.Source.Copy();
                position.Text = text;
                cells.Add(position);
            }
            BlockRefs(result, file, rows, "сохраните отчёт по актуальному бланку: строка должна быть на месте");
            BlockRefs(result, file, cells, "исправьте отчёт так, чтобы ячейка совпадала с объединением бланка");
        }

        /// <summary>One blocking line per item, each with its own place. The place is dropped when there is none.</summary>
        private static void BlockRefs(QuickRunResult result, string fileName, List<SourceRef> items, string action)
        {
            for (int i = 0; i < items.Count && i < MaxCellProblemsPerFile; i++)
            {
                SourceRef item = items[i];
                Block(result, fileName, item.Text, action, item.Table > 0 ? item : null);
            }
            if (items.Count > MaxCellProblemsPerFile)
            {
                Block(result, fileName, "ещё строк: " + (items.Count - MaxCellProblemsPerFile).ToString(CultureInfo.InvariantCulture), action);
            }
        }

        private static string StructureDetails(ZoneReading reading)
        {
            List<string> parts = new List<string>();
            parts.Add("таблиц " + reading.TablesMatched.ToString(CultureInfo.InvariantCulture) +
                      " из " + reading.TablesExpected.ToString(CultureInfo.InvariantCulture));
            if (reading.UnmatchedRows.Count > 0) parts.Add("неузнанных строк: " + reading.UnmatchedRows.Count.ToString(CultureInfo.InvariantCulture));
            if (reading.MissingColumns.Count > 0) parts.Add("нет колонок: " + reading.MissingColumns.Count.ToString(CultureInfo.InvariantCulture));
            if (reading.ExtraColumns.Count > 0) parts.Add("лишних колонок: " + reading.ExtraColumns.Count.ToString(CultureInfo.InvariantCulture));
            return string.Join(", ", parts.ToArray());
        }

        // ------------------------------------------------------------------ helpers

        /// <summary>A protocol path that does not exist yet, next to the summary: base_протокол.csv, then (2), ...</summary>
        public static string UniqueProtocolPath(string folder, string baseName)
        {
            string candidate = Path.Combine(folder, baseName + "_протокол.csv");
            int n = 2;
            while (File.Exists(candidate))
            {
                candidate = Path.Combine(folder, baseName + "_протокол (" + n.ToString(CultureInfo.InvariantCulture) + ").csv");
                n++;
            }
            return candidate;
        }

        private static void TryDelete(string path)
        {
            try { if (File.Exists(path)) File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        /// <summary>
        /// Warnings that mean a figure would be missing from the total or a report differs from the blank.
        /// «themes-missing» (no section 3.2 means nothing to carry) and «test-summary» (the mandatory test marker) do not block.
        /// </summary>
        public static bool IsBlockingWarning(string code)
        {
            return code == "foreign-table" || code == "columns-differ" || code == "isolated-values";
        }

        private static void Block(QuickRunResult result, string fileName, string problem, string action, SourceRef where = null)
        {
            AddNote(result, fileName, problem, action, where);
            result.HasOtherBlocks = true;
        }

        /// <summary>Numbers beyond the signed grid of section bands, ignored and listed in the protocol.</summary>
        private static int CountIgnored(ReportSet set)
        {
            int n = 0;
            for (int i = 0; i < set.Slots.Count; i++)
            {
                if (set.Slots[i].Reading != null) n += set.Slots[i].Reading.IgnoredTrailers.Count;
            }
            return n;
        }

        /// <summary>A blocking line that is not a blocker by itself (a counting line after the listed items).</summary>
        private static void AddNote(QuickRunResult result, string fileName, string problem, string action, SourceRef where = null)
        {
            QuickProblem item = new QuickProblem();
            item.FileName = fileName ?? string.Empty;
            item.Problem = problem ?? string.Empty;
            item.Action = action ?? string.Empty;
            item.Where = where;
            result.Problems.Add(item);
        }

        /// <summary>An isolated number that blocks until its exact field is confirmed by the operator.</summary>
        private static void BlockIsolated(QuickRunResult result, string fileName, IsolatedCell cell, string problem, string action)
        {
            result.BlockingIsolated.Add(cell);
            AddNote(result, fileName, problem, action, cell.Source);
        }

        private static QuickRunResult Finish(QuickRunResult result)
        {
            result.Built = false;
            result.OutputPath = string.Empty;
            if (result.Problems.Count > 0)
            {
                result.StatusLine = "Свод не создан: проблем " + result.Problems.Count.ToString(CultureInfo.InvariantCulture) +
                                    ". Исправьте по списку и нажмите «Свести отчёт» снова.";
            }
            return result;
        }

        private static void AddTo(Dictionary<string, List<ZoneSlot>> map, string key, ZoneSlot slot)
        {
            List<ZoneSlot> list;
            if (!map.TryGetValue(key, out list))
            {
                list = new List<ZoneSlot>();
                map[key] = list;
            }
            list.Add(slot);
        }

        private static bool AllSameHash(List<ZoneSlot> slots)
        {
            for (int i = 1; i < slots.Count; i++)
            {
                if (!string.Equals(slots[i].Sha256, slots[0].Sha256, StringComparison.Ordinal)) return false;
            }
            return true;
        }

        private static string JoinNames(List<ZoneSlot> slots)
        {
            List<string> names = new List<string>();
            for (int i = 0; i < slots.Count; i++) names.Add(slots[i].FileName);
            return string.Join(", ", names.ToArray());
        }
    }

    /// <summary>
    /// Command-line options of the simple screen. They only pre-fill the fields; nothing runs by itself.
    /// Accepted forms: --input "путь", --input=путь (same for --output, --period, --template).
    /// </summary>
    public sealed class QuickArgs
    {
        public string Input = string.Empty;
        public string Output = string.Empty;
        public string Period = string.Empty;
        public string Template = string.Empty;

        /// <summary>Signatures of isolated fields confirmed as excluded (repeatable --exclude-isolated).</summary>
        public readonly List<string> ExcludeIsolated = new List<string>();
        public readonly List<string> Unknown = new List<string>();

        public static QuickArgs Parse(string[] args)
        {
            QuickArgs result = new QuickArgs();
            if (args == null) return result;

            for (int i = 0; i < args.Length; i++)
            {
                string arg = args[i] ?? string.Empty;
                string name = arg;
                string value = null;

                int eq = arg.IndexOf('=');
                if (arg.StartsWith("--", StringComparison.Ordinal) && eq > 0)
                {
                    name = arg.Substring(0, eq);
                    value = arg.Substring(eq + 1);
                }

                string key = name.ToLowerInvariant();
                if (key != "--input" && key != "--output" && key != "--period" && key != "--template" &&
                    key != "--exclude-isolated" && key != "--exclude-field")
                {
                    result.Unknown.Add(arg);
                    continue;
                }

                if (value == null)
                {
                    if (i + 1 >= args.Length)
                    {
                        result.Unknown.Add(arg + " (нет значения)");
                        continue;
                    }
                    i++;
                    value = args[i] ?? string.Empty;
                }

                value = value.Trim().Trim('"');
                switch (key)
                {
                    case "--input": result.Input = value; break;
                    case "--output": result.Output = value; break;
                    case "--period": result.Period = value; break;
                    case "--template": result.Template = value; break;
                    case "--exclude-isolated":
                    case "--exclude-field": result.ExcludeIsolated.Add(value); break;
                }
            }
            return result;
        }
    }
}
