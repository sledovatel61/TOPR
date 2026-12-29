using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace Topr.Core
{
    /// <summary>Per-file state shown in the list. Nothing here is inferred from the file name.</summary>
    public sealed class ZoneSlot
    {
        public string FilePath = string.Empty;
        public string FileName = string.Empty;
        public string Sha256 = string.Empty;
        public long Size;

        /// <summary>Explicit operator mapping. Empty until the operator says which zone this is.</summary>
        public string Zone = string.Empty;
        public string Version = string.Empty;
        public bool Accepted;

        public ZoneReading Reading;
        public string StatusText = "не прочитан";
        public Severity StatusSeverity = Severity.Info;

        public bool Readable
        {
            get { return Reading != null && Reading.Readable; }
        }
    }

    public sealed class ValidationResult
    {
        public readonly IssueList Issues = new IssueList();
        public readonly List<AcceptedZone> Accepted = new List<AcceptedZone>();

        public bool CanBuild
        {
            get { return !Issues.HasErrors && Accepted.Count > 0; }
        }
    }

    /// <summary>
    /// The set of reports found in a folder plus the operator's explicit mapping.
    /// Duplicates are found by content hash, not by name; two editions of one zone are a
    /// conflict that the operator has to resolve, never a silent "last file wins".
    /// </summary>
    public sealed class ReportSet
    {
        public readonly List<ZoneSlot> Slots = new List<ZoneSlot>();
        public readonly IssueList ScanIssues = new IssueList();

        public int Count { get { return Slots.Count; } }

        public void Clear()
        {
            Slots.Clear();
            ScanIssues.Clear();
        }

        public void Scan(string folder, TemplateModel template, IDictionary<string, string> rowBindings)
        {
            Clear();
            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder))
            {
                ScanIssues.Add(Severity.Error, "folder", "папка с отчётами не найдена: " + folder, folder ?? string.Empty);
                return;
            }

            List<string> files = new List<string>();
            try
            {
                // One enumeration with an exact extension check. A search pattern such as "*.doc"
                // also matches "*.docx" on Windows (8.3 short-name rule), which listed every .docx twice.
                string[] found = Directory.GetFiles(folder);
                for (int i = 0; i < found.Length; i++)
                {
                    if (!IsReportExtension(Path.GetExtension(found[i]))) continue;
                    string name = Path.GetFileName(found[i]);
                    if (name.StartsWith("~$", StringComparison.Ordinal)) continue;   // Word lock files
                    if (name.StartsWith("_", StringComparison.Ordinal)) continue;    // our own outputs
                    files.Add(found[i]);
                }
            }
            catch (Exception ex)
            {
                ScanIssues.Add(Severity.Error, "folder-read", "папка не читается: " + ex.Message, folder);
                return;
            }

            files.Sort(StringComparer.OrdinalIgnoreCase);
            if (files.Count > Limits.MaxReports)
            {
                ScanIssues.Add(Severity.Warning, "too-many",
                    "в папке " + files.Count + " файлов, обрабатываются первые " + Limits.MaxReports, folder);
                files.RemoveRange(Limits.MaxReports, files.Count - Limits.MaxReports);
            }

            for (int i = 0; i < files.Count; i++)
            {
                ZoneSlot slot = new ZoneSlot();
                slot.FilePath = files[i];
                slot.FileName = Path.GetFileName(files[i]);
                slot.Sha256 = Hashing.Sha256File(files[i]);
                try { slot.Size = new FileInfo(files[i]).Length; }
                catch (Exception) { slot.Size = 0; }

                slot.Reading = ReportReader.Read(files[i], template, rowBindings);
                Describe(slot);
                Slots.Add(slot);
            }

            if (Slots.Count == 0)
            {
                ScanIssues.Add(Severity.Warning, "no-files", "в папке не найдено ни одного .docx/.doc/.rtf", folder);
            }
        }

        /// <summary>Report files the scan takes: exact extension, case-insensitive. Old formats are listed so that the reader can explain them.</summary>
        public static bool IsReportExtension(string extension)
        {
            if (string.IsNullOrEmpty(extension)) return false;
            return string.Equals(extension, ".docx", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(extension, ".doc", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(extension, ".rtf", StringComparison.OrdinalIgnoreCase);
        }

        public static void Describe(ZoneSlot slot)
        {
            if (slot == null) return;
            ZoneReading r = slot.Reading;

            if (r == null) { slot.StatusText = "не прочитан"; slot.StatusSeverity = Severity.Error; return; }

            if (!r.Readable)
            {
                slot.StatusText = r.Format == null ? "не читается" : r.Format.KindText;
                slot.StatusSeverity = Severity.Error;
                return;
            }

            if (r.StructureComplete)
            {
                slot.StatusText = "структура совпадает; изолированных: " + r.IsolatedCount;
                slot.StatusSeverity = r.IsolatedCount == 0 ? Severity.Info : Severity.Warning;
                return;
            }

            List<string> parts = new List<string>();
            if (r.TablesMatched != r.TablesExpected) parts.Add("таблиц " + r.TablesMatched + "/" + r.TablesExpected);
            if (r.UnmatchedRows.Count > 0) parts.Add("неопознанных строк: " + r.UnmatchedRows.Count);
            if (r.ExtraColumns.Count > 0) parts.Add("лишних колонок: " + r.ExtraColumns.Count);
            if (r.MissingColumns.Count > 0) parts.Add("нет колонок: " + r.MissingColumns.Count);
            if (parts.Count == 0) parts.Add("изолированных позиций: " + r.IsolatedCount);

            slot.StatusText = "структура не совпадает: " + string.Join(", ", parts.ToArray());
            slot.StatusSeverity = Severity.Warning;
        }

        /// <summary>Find duplicate content and two editions of one zone. Never resolves them silently.</summary>
        public ValidationResult Validate()
        {
            ValidationResult result = new ValidationResult();

            Dictionary<string, List<ZoneSlot>> byHash = new Dictionary<string, List<ZoneSlot>>();
            Dictionary<string, List<ZoneSlot>> byZone = new Dictionary<string, List<ZoneSlot>>();

            for (int i = 0; i < Slots.Count; i++)
            {
                ZoneSlot slot = Slots[i];
                if (string.IsNullOrEmpty(slot.Sha256)) continue;

                List<ZoneSlot> same;
                if (!byHash.TryGetValue(slot.Sha256, out same)) { same = new List<ZoneSlot>(); byHash[slot.Sha256] = same; }
                same.Add(slot);

                if (slot.Zone.Length > 0)
                {
                    List<ZoneSlot> zoneList;
                    if (!byZone.TryGetValue(slot.Zone, out zoneList)) { zoneList = new List<ZoneSlot>(); byZone[slot.Zone] = zoneList; }
                    zoneList.Add(slot);
                }
            }

            foreach (KeyValuePair<string, List<ZoneSlot>> kv in byHash)
            {
                if (kv.Value.Count < 2) continue;
                List<string> names = new List<string>();
                List<string> acceptedZones = new List<string>();
                int accepted = 0;
                for (int i = 0; i < kv.Value.Count; i++)
                {
                    names.Add(kv.Value[i].FileName);
                    if (!kv.Value[i].Accepted) continue;
                    accepted++;
                    if (kv.Value[i].Zone.Length > 0 && !acceptedZones.Contains(kv.Value[i].Zone))
                    {
                        acceptedZones.Add(kv.Value[i].Zone);
                    }
                }

                if (accepted >= 2 && acceptedZones.Count > 1)
                {
                    result.Issues.Add(Severity.Error, "hidden-duplicate-accepted",
                        "одинаковое содержимое (sha256 " + Hashing.Short(kv.Key, 12) + ") принято как разные зоны (" +
                        string.Join(", ", acceptedZones.ToArray()) + "). Это скрытый повтор: снимите принятие с одной зоны.",
                        string.Empty);
                }
                else
                {
                    result.Issues.Add(Severity.Warning, "hash-duplicate",
                        "одинаковое содержимое (sha256 " + Hashing.Short(kv.Key, 12) + ") у файлов: " +
                        string.Join(", ", names.ToArray()) + ". Это скрытый повтор, а не два разных отчёта.", string.Empty);
                }
            }

            foreach (KeyValuePair<string, List<ZoneSlot>> kv in byZone)
            {
                List<ZoneSlot> list = kv.Value;
                if (list.Count < 2) continue;

                bool sameHash = true;
                for (int i = 1; i < list.Count; i++)
                {
                    if (!string.Equals(list[i].Sha256, list[0].Sha256, StringComparison.Ordinal)) { sameHash = false; break; }
                }

                if (sameHash)
                {
                    result.Issues.Add(Severity.Warning, "zone-copy",
                        "зона «" + kv.Key + "»: несколько копий одного и того же файла", kv.Key);
                }
                else
                {
                    result.Issues.Add(Severity.Warning, "zone-two-editions",
                        "зона «" + kv.Key + "»: две редакции (" + list.Count + " файла, разное содержимое). " +
                        "Нужно явно принять одну.", kv.Key);
                }
            }

            int acceptedInZone = 0;
            Dictionary<string, int> acceptedPerZone = new Dictionary<string, int>();

            for (int i = 0; i < Slots.Count; i++)
            {
                ZoneSlot slot = Slots[i];
                if (!slot.Accepted) continue;
                acceptedInZone++;

                if (slot.Zone.Length == 0)
                {
                    result.Issues.Add(Severity.Error, "accepted-without-zone",
                        "файл принят, но зона не указана: " + slot.FileName, slot.FileName);
                    continue;
                }

                if (!slot.Readable)
                {
                    result.Issues.Add(Severity.Error, "accepted-unreadable",
                        "файл принят, но не прочитан: " + slot.FileName + " (" + slot.StatusText + ")", slot.FileName);
                    continue;
                }

                int n;
                acceptedPerZone.TryGetValue(slot.Zone, out n);
                acceptedPerZone[slot.Zone] = n + 1;

                AcceptedZone az = new AcceptedZone();
                az.Zone = slot.Zone;
                az.Version = slot.Version;
                az.FilePath = slot.FilePath;
                az.Reading = slot.Reading;
                result.Accepted.Add(az);
            }

            foreach (KeyValuePair<string, int> kv in acceptedPerZone)
            {
                if (kv.Value > 1)
                {
                    result.Issues.Add(Severity.Error, "zone-conflict",
                        "зона «" + kv.Key + "» принята " + kv.Value + " раза. Оставьте одну редакцию.", kv.Key);
                }
            }

            if (acceptedInZone == 0)
            {
                result.Issues.Add(Severity.Error, "no-accepted",
                    "ни один отчёт не принят: отметьте «Принят» у нужных строк (зона указывается вручную)", string.Empty);
            }

            for (int i = 0; i < Slots.Count; i++)
            {
                ZoneSlot slot = Slots[i];
                if (!slot.Accepted && slot.Zone.Length > 0 && slot.Readable) continue;

                if (slot.Readable && slot.Zone.Length == 0)
                {
                    result.Issues.Add(Severity.Info, "zone-not-mapped",
                        "зона не сопоставлена: " + slot.FileName + " (имя файла не считается зоной автоматически)",
                        slot.FileName);
                }
            }

            return result;
        }

        public List<ZoneSlot> AcceptedSlots()
        {
            List<ZoneSlot> list = new List<ZoneSlot>();
            for (int i = 0; i < Slots.Count; i++) if (Slots[i].Accepted) list.Add(Slots[i]);
            return list;
        }

        /// <summary>Mapping/audit trail. TSV so that it opens in any editor and in Excel.</summary>
        public static bool SaveMapping(string path, ReportSet set, out string error)
        {
            error = null;
            try
            {
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("zone\tversion\taccepted\tfile\tsha256\tsize\tstatus");
                for (int i = 0; i < set.Slots.Count; i++)
                {
                    ZoneSlot s = set.Slots[i];
                    sb.Append(s.Zone).Append('\t')
                      .Append(s.Version).Append('\t')
                      .Append(s.Accepted ? "да" : "нет").Append('\t')
                      .Append(s.FileName).Append('\t')
                      .Append(s.Sha256).Append('\t')
                      .Append(s.Size.ToString(CultureInfo.InvariantCulture)).Append('\t')
                      .Append(s.StatusText).AppendLine();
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
    }

    /// <summary>Remembers the approved template path and the last folder/period between runs.</summary>
    public sealed class PilotSettings
    {
        public string TemplatePath = string.Empty;
        public string LastFolder = string.Empty;
        public string Period = string.Empty;
        public string OutputFolder = string.Empty;

        public static string DirectoryPath
        {
            get
            {
                string root = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
                return Path.Combine(root, "ToprPilot");
            }
        }

        public static string FilePath
        {
            get { return Path.Combine(DirectoryPath, "settings.ini"); }
        }

        public static PilotSettings Load()
        {
            PilotSettings settings = new PilotSettings();
            try
            {
                if (!File.Exists(FilePath)) return settings;
                string[] lines = File.ReadAllLines(FilePath, Encoding.UTF8);
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i];
                    if (line.Length == 0) continue;
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string key = line.Substring(0, eq).Trim();
                    string value = line.Substring(eq + 1).Trim();
                    if (key == "TemplatePath") settings.TemplatePath = value;
                    else if (key == "LastFolder") settings.LastFolder = value;
                    else if (key == "Period") settings.Period = value;
                    else if (key == "OutputFolder") settings.OutputFolder = value;
                }
            }
            catch (Exception)
            {
                // Settings are a convenience only; never fail the app because of them.
            }
            return settings;
        }

        public void Save()
        {
            try
            {
                if (!Directory.Exists(DirectoryPath)) Directory.CreateDirectory(DirectoryPath);
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("TemplatePath=" + TemplatePath);
                sb.AppendLine("LastFolder=" + LastFolder);
                sb.AppendLine("Period=" + Period);
                sb.AppendLine("OutputFolder=" + OutputFolder);
                File.WriteAllText(FilePath, sb.ToString(), new UTF8Encoding(false));
            }
            catch (Exception)
            {
                // ignore
            }
        }
    }
}
