using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace Topr.Core
{
    /// <summary>
    /// The folder the user chose for each period (half-year or year), kept between launches.
    /// Stored in its own file so that PilotSettings (which rewrites its fixed keys) never drops it.
    /// File format: one «Folder.&lt;период&gt;=&lt;папка&gt;» line per period. Only the first '=' separates key and value.
    /// </summary>
    public sealed class PeriodFolderStore
    {
        private const string KeyPrefix = "Folder.";

        // Keys written before the years were dropped: «Folder.II полугодие 2026».
        private static readonly Regex LegacyYearKey = new Regex(@"^Folder\.((?:II|I) полугодие) \d{4}$", RegexOptions.CultureInvariant);
        private readonly string _path;
        private readonly Dictionary<string, string> _folders = new Dictionary<string, string>(StringComparer.Ordinal);

        public PeriodFolderStore(string path)
        {
            _path = path ?? string.Empty;
            Load();
        }

        /// <summary>%APPDATA%\ToprPilot\folders.ini</summary>
        public static string DefaultPath
        {
            get
            {
                string root = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
                return Path.Combine(root, "ToprPilot", "folders.ini");
            }
        }

        /// <summary>The remembered folder for the period, or null when none was chosen.</summary>
        public string Get(string period)
        {
            string folder;
            string key = KeyFor(period);
            if (key == null) return null;
            return _folders.TryGetValue(key, out folder) ? folder : null;
        }

        /// <summary>
        /// Remembers the folder for the period and writes the file. Empty input is ignored, so a cancelled
        /// dialog that returns nothing never changes what was saved before.
        /// </summary>
        public bool Set(string period, string folder)
        {
            string key = KeyFor(period);
            if (key == null || string.IsNullOrEmpty(folder)) return false;
            _folders[key] = folder;
            return Save();
        }

        /// <summary>Forgets the folder for the period: the default folder applies again.</summary>
        public bool Remove(string period)
        {
            string key = KeyFor(period);
            if (key == null) return false;
            _folders.Remove(key);
            return Save();
        }

        private static string KeyFor(string period)
        {
            if (string.IsNullOrEmpty(period)) return null;
            string clean = period.Replace('\r', ' ').Replace('\n', ' ').Trim();
            if (clean.Length == 0) return null;
            return KeyPrefix + (QuickRun.HalfYearFromText(clean) ?? clean);
        }

        /// <summary>
        /// A folder remembered under a key with a year becomes the folder of its half-year. The newest year wins among
        /// several legacy keys; a key written without a year is kept as it is.
        /// </summary>
        private void MigrateYearKeys()
        {
            HashSet<string> current = new HashSet<string>(StringComparer.Ordinal);
            List<string> legacy = new List<string>();
            foreach (string key in _folders.Keys)
            {
                if (LegacyYearKey.IsMatch(key)) legacy.Add(key);
                else current.Add(key);
            }
            legacy.Sort(StringComparer.Ordinal);
            for (int i = 0; i < legacy.Count; i++)
            {
                string key = legacy[i];
                string halfKey = KeyPrefix + LegacyYearKey.Match(key).Groups[1].Value;
                if (!current.Contains(halfKey)) _folders[halfKey] = _folders[key];
                _folders.Remove(key);
            }
        }

        private void Load()
        {
            try
            {
                if (_path.Length == 0 || !File.Exists(_path)) return;
                string[] lines = File.ReadAllLines(_path, Encoding.UTF8);
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i];
                    int eq = line.IndexOf('=');
                    if (eq <= KeyPrefix.Length) continue;
                    string key = line.Substring(0, eq).Trim();
                    if (!key.StartsWith(KeyPrefix, StringComparison.Ordinal)) continue;
                    string folder = line.Substring(eq + 1).Trim();
                    if (folder.Length == 0) continue;
                    _folders[key] = folder;
                }
                MigrateYearKeys();
            }
            catch (Exception)
            {
                // A broken file must not stop the program: the default folders are used instead.
            }
        }

        private bool Save()
        {
            try
            {
                if (_path.Length == 0) return false;
                string dir = Path.GetDirectoryName(_path);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);

                StringBuilder sb = new StringBuilder();
                foreach (KeyValuePair<string, string> pair in _folders)
                {
                    sb.Append(pair.Key).Append('=').Append(pair.Value).Append(Environment.NewLine);
                }
                File.WriteAllText(_path, sb.ToString(), new UTF8Encoding(false));
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }
    }
}
