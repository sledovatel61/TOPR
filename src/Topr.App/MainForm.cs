using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Topr.Core;

namespace Topr.App
{
    public sealed class MainForm : Form
    {
        private readonly PilotSettings _settings;
        private readonly Dictionary<string, string> _rowBindings = new Dictionary<string, string>();
        private TemplateModel _template;
        private readonly ReportSet _reports = new ReportSet();
        private PilotSummary _summary;
        private bool _updating;

        private TextBox _txtTemplate;
        private Button _btnTemplate;
        private Label _lblTemplateInfo;
        private TextBox _txtPeriod;
        private TextBox _txtFolder;
        private Button _btnFolder;
        private Button _btnScan;
        private TabControl _tabs;
        private DataGridView _gridReports;
        private DataGridView _gridSummary;
        private Label _lblBanner;
        private Label _lbl32;
        private ToolStripStatusLabel _statusLabel;

        public MainForm()
        {
            _settings = PilotSettings.Load();
            BuildUi();
            RestoreSettings();
        }

        private void BuildUi()
        {
            SuspendLayout();

            Text = "ТОПР — пилот: тестовый свод зональных отчётов";
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(1180, 760);
            MinimumSize = new Size(980, 640);
            AutoScaleMode = AutoScaleMode.Font;
            Font = new Font("Segoe UI", 9F);

            _tabs = new TabControl();
            _tabs.Dock = DockStyle.Fill;
            _tabs.TabPages.Add(BuildReportsTab());
            _tabs.TabPages.Add(BuildSummaryTab());

            Panel top = BuildTopPanel();

            StatusStrip status = new StatusStrip();
            _statusLabel = new ToolStripStatusLabel("Готов. Шаблон не выбран.");
            _statusLabel.Spring = true;
            _statusLabel.TextAlign = ContentAlignment.MiddleLeft;
            status.Items.Add(_statusLabel);

            // Dock order: Fill first, then Top/Bottom.
            Controls.Add(_tabs);
            Controls.Add(top);
            Controls.Add(status);

            ResumeLayout(true);
        }

        private Panel BuildTopPanel()
        {
            Panel top = new Panel();
            top.Dock = DockStyle.Top;
            top.Height = 186;
            top.Padding = new Padding(6);

            GroupBox gbTemplate = new GroupBox();
            gbTemplate.Text = "1. Утверждённый шаблон (чистый бланк DOCX, выбранный один раз)";
            gbTemplate.SetBounds(8, 4, 1150, 84);
            gbTemplate.Anchor = AnchorStyles.Left | AnchorStyles.Top | AnchorStyles.Right;

            _txtTemplate = new TextBox();
            _txtTemplate.ReadOnly = true;
            _txtTemplate.SetBounds(12, 24, 940, 24);
            _txtTemplate.Anchor = AnchorStyles.Left | AnchorStyles.Top | AnchorStyles.Right;
            _txtTemplate.BackColor = SystemColors.Window;

            _btnTemplate = new Button();
            _btnTemplate.Text = "Выбрать шаблон…";
            _btnTemplate.SetBounds(960, 22, 170, 28);
            _btnTemplate.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnTemplate.Click += delegate { ChooseTemplate(); };

            _lblTemplateInfo = new Label();
            _lblTemplateInfo.SetBounds(12, 52, 1120, 24);
            _lblTemplateInfo.Anchor = AnchorStyles.Left | AnchorStyles.Top | AnchorStyles.Right;
            _lblTemplateInfo.ForeColor = Color.DimGray;
            _lblTemplateInfo.Text = "Шаблон не выбран. Пользователь получает свой утверждённый бланк локально.";

            gbTemplate.Controls.Add(_txtTemplate);
            gbTemplate.Controls.Add(_btnTemplate);
            gbTemplate.Controls.Add(_lblTemplateInfo);

            GroupBox gbData = new GroupBox();
            gbData.Text = "2. Период и папка с отчётами зон";
            gbData.SetBounds(8, 94, 1150, 86);
            gbData.Anchor = AnchorStyles.Left | AnchorStyles.Top | AnchorStyles.Right;

            Label lblPeriod = new Label();
            lblPeriod.Text = "Период:";
            lblPeriod.SetBounds(12, 26, 60, 20);

            _txtPeriod = new TextBox();
            _txtPeriod.SetBounds(76, 22, 150, 24);
            _txtPeriod.Text = "2025-Q4";

            Label lblPeriodHint = new Label();
            lblPeriodHint.Text = "например: 2025-Q4, 2025-H1, 2025-9М, 2025-ГОД";
            lblPeriodHint.SetBounds(236, 26, 340, 20);
            lblPeriodHint.ForeColor = Color.DimGray;

            Label lblFolder = new Label();
            lblFolder.Text = "Папка:";
            lblFolder.SetBounds(12, 56, 60, 20);

            _txtFolder = new TextBox();
            _txtFolder.SetBounds(76, 52, 740, 24);
            _txtFolder.Anchor = AnchorStyles.Left | AnchorStyles.Top | AnchorStyles.Right;

            _btnFolder = new Button();
            _btnFolder.Text = "Выбрать папку…";
            _btnFolder.SetBounds(826, 50, 150, 28);
            _btnFolder.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnFolder.Click += delegate { ChooseFolder(); };

            _btnScan = new Button();
            _btnScan.Text = "Сканировать";
            _btnScan.SetBounds(986, 50, 150, 28);
            _btnScan.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnScan.Click += delegate { ScanFolder(); };

            gbData.Controls.Add(lblPeriod);
            gbData.Controls.Add(_txtPeriod);
            gbData.Controls.Add(lblPeriodHint);
            gbData.Controls.Add(lblFolder);
            gbData.Controls.Add(_txtFolder);
            gbData.Controls.Add(_btnFolder);
            gbData.Controls.Add(_btnScan);

            top.Controls.Add(gbTemplate);
            top.Controls.Add(gbData);
            return top;
        }

        private TabPage BuildReportsTab()
        {
            TabPage page = new TabPage("Отчёты зон (до 20)");

            _gridReports = new DataGridView();
            _gridReports.Dock = DockStyle.Fill;
            _gridReports.AutoGenerateColumns = false;
            _gridReports.AllowUserToAddRows = false;
            _gridReports.AllowUserToDeleteRows = false;
            _gridReports.RowHeadersVisible = false;
            _gridReports.MultiSelect = false;
            _gridReports.SelectionMode = DataGridViewSelectionMode.CellSelect;
            _gridReports.EditMode = DataGridViewEditMode.EditOnEnter;
            _gridReports.BackgroundColor = SystemColors.Window;

            AddCheckColumn(_gridReports, "colAccepted", "Принят", 56);
            AddTextColumn(_gridReports, "colZone", "Зона", 110, false);
            AddTextColumn(_gridReports, "colVersion", "Версия", 80, false);
            AddTextColumn(_gridReports, "colFile", "Файл", 260, true);
            AddTextColumn(_gridReports, "colStatus", "Статус", 420, true);
            AddTextColumn(_gridReports, "colCells", "Прочитано", 150, true);

            _gridReports.CellValueChanged += OnReportsCellValueChanged;
            _gridReports.CurrentCellDirtyStateChanged += delegate
            {
                if (_gridReports.IsCurrentCellDirty)
                {
                    _gridReports.CommitEdit(DataGridViewDataErrorContexts.Commit);
                }
            };

            Panel bar = new Panel();
            bar.Dock = DockStyle.Top;
            bar.Height = 44;

            Button btnGuess = new Button();
            btnGuess.Text = "Зоны по имени файла (черновик)";
            btnGuess.SetBounds(6, 8, 240, 28);
            btnGuess.Click += delegate { GuessZonesFromNames(); };

            Button btnSources = new Button();
            btnSources.Text = "Источники цифр…";
            btnSources.SetBounds(252, 8, 160, 28);
            btnSources.Click += delegate { ShowSources(); };

            Button btnResolve = new Button();
            btnResolve.Text = "Разрешить строки…";
            btnResolve.SetBounds(418, 8, 160, 28);
            btnResolve.Click += delegate { ResolveRows(); };

            Button btnCheck = new Button();
            btnCheck.Text = "Проверить";
            btnCheck.SetBounds(584, 8, 110, 28);
            btnCheck.Click += delegate { CheckReports(); };

            Label hint = new Label();
            hint.Text = "Зона вводится вручную: имя файла по умолчанию не считается истиной.";
            hint.SetBounds(704, 14, 460, 20);
            hint.ForeColor = Color.DimGray;
            hint.Anchor = AnchorStyles.Left | AnchorStyles.Top | AnchorStyles.Right;

            bar.Controls.Add(btnGuess);
            bar.Controls.Add(btnSources);
            bar.Controls.Add(btnResolve);
            bar.Controls.Add(btnCheck);
            bar.Controls.Add(hint);

            page.Controls.Add(_gridReports);
            page.Controls.Add(bar);
            return page;
        }

        private TabPage BuildSummaryTab()
        {
            TabPage page = new TabPage("Тестовый свод");

            _gridSummary = new DataGridView();
            _gridSummary.Dock = DockStyle.Fill;
            _gridSummary.AutoGenerateColumns = false;
            _gridSummary.AllowUserToAddRows = false;
            _gridSummary.AllowUserToDeleteRows = false;
            _gridSummary.ReadOnly = true;
            _gridSummary.RowHeadersVisible = false;
            _gridSummary.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _gridSummary.BackgroundColor = SystemColors.Window;

            AddTextColumn(_gridSummary, "sTable", "Таблица", 60, true);
            AddTextColumn(_gridSummary, "sBlock", "Блок", 200, true);
            AddTextColumn(_gridSummary, "sRow", "Строка", 280, true);
            AddTextColumn(_gridSummary, "sColumn", "Колонка", 240, true);
            AddTextColumn(_gridSummary, "sSum", "Сумма (тест)", 100, true);
            AddTextColumn(_gridSummary, "sIncluded", "Учтено зон", 90, true);
            AddTextColumn(_gridSummary, "sZeros", "«0»", 50, true);
            AddTextColumn(_gridSummary, "sEmpty", "Пусто", 60, true);
            AddTextColumn(_gridSummary, "sNa", "Н/п", 50, true);
            AddTextColumn(_gridSummary, "sIsolated", "Изолир.", 70, true);
            AddTextColumn(_gridSummary, "sNote", "Примечание", 320, true);

            Panel bar = new Panel();
            bar.Dock = DockStyle.Top;
            bar.Height = 44;

            Button btnCalc = new Button();
            btnCalc.Text = "Рассчитать тестовый свод";
            btnCalc.SetBounds(6, 8, 200, 28);
            btnCalc.Click += delegate { Calculate(); };

            Button btnExport = new Button();
            btnExport.Text = "Экспорт DOCX по копии шаблона…";
            btnExport.SetBounds(212, 8, 240, 28);
            btnExport.Click += delegate { ExportDocx(); };

            Button btnCsv = new Button();
            btnCsv.Text = "CSV протокол…";
            btnCsv.SetBounds(458, 8, 150, 28);
            btnCsv.Click += delegate { ExportCsv(); };

            bar.Controls.Add(btnCalc);
            bar.Controls.Add(btnExport);
            bar.Controls.Add(btnCsv);

            _lbl32 = new Label();
            _lbl32.Dock = DockStyle.Top;
            _lbl32.Height = 34;
            _lbl32.ForeColor = Color.DarkSlateBlue;
            _lbl32.Text = "Раздел 3.2 (сведения о темах, знак «+») НЕ сводится автоматически: он читается как список " +
                          "и попадает только в источники и в CSV. Служебные строки, шапки и заголовки блоков не редактируются.";

            _lblBanner = new Label();
            _lblBanner.Dock = DockStyle.Top;
            _lblBanner.Height = 46;
            _lblBanner.Font = new Font(Font, FontStyle.Bold);
            _lblBanner.ForeColor = Color.Firebrick;
            _lblBanner.Text = "ТЕСТОВЫЙ СВОД: карта аддитивности не утверждена. Суммы по совпадающим количественным " +
                              "полям — тестовые и не являются готовым официальным отчётом.";

            page.Controls.Add(_gridSummary);
            page.Controls.Add(bar);
            page.Controls.Add(_lbl32);
            page.Controls.Add(_lblBanner);
            return page;
        }

        private static void AddTextColumn(DataGridView grid, string name, string header, int width, bool readOnly)
        {
            DataGridViewTextBoxColumn column = new DataGridViewTextBoxColumn();
            column.Name = name;
            column.HeaderText = header;
            column.Width = width;
            column.ReadOnly = readOnly;
            column.SortMode = DataGridViewColumnSortMode.NotSortable;
            grid.Columns.Add(column);
        }

        private static void AddCheckColumn(DataGridView grid, string name, string header, int width)
        {
            DataGridViewCheckBoxColumn column = new DataGridViewCheckBoxColumn();
            column.Name = name;
            column.HeaderText = header;
            column.Width = width;
            column.SortMode = DataGridViewColumnSortMode.NotSortable;
            grid.Columns.Add(column);
        }

        // ------------------------------------------------------------------ settings

        private void RestoreSettings()
        {
            _txtPeriod.Text = string.IsNullOrEmpty(_settings.Period) ? "2025-Q4" : _settings.Period;
            _txtFolder.Text = _settings.LastFolder ?? string.Empty;

            if (!string.IsNullOrEmpty(_settings.TemplatePath) && File.Exists(_settings.TemplatePath))
            {
                LoadTemplate(_settings.TemplatePath, true);
            }
        }

        private void SaveSettings()
        {
            _settings.TemplatePath = _template == null ? string.Empty : _template.Path;
            _settings.LastFolder = _txtFolder.Text.Trim();
            _settings.Period = _txtPeriod.Text.Trim();
            _settings.Save();
        }

        // ------------------------------------------------------------------ template

        private void ChooseTemplate()
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Title = "Утверждённый шаблон ТОПР (DOCX)";
                dialog.Filter = "Документ Word (*.docx)|*.docx|Все файлы (*.*)|*.*";
                dialog.CheckFileExists = true;
                if (dialog.ShowDialog(this) != DialogResult.OK) return;

                LoadTemplate(dialog.FileName, false);
            }
        }

        private void LoadTemplate(string path, bool silent)
        {
            Cursor = Cursors.WaitCursor;
            try
            {
                TemplateModel model = TemplateExtractor.Extract(path);
                _template = model;
                _txtTemplate.Text = path;
                _summary = null;
                _gridSummary.Rows.Clear();
                _reports.Clear();
                _gridReports.Rows.Clear();

                if (!model.IsValid)
                {
                    _lblTemplateInfo.ForeColor = Color.Firebrick;
                    _lblTemplateInfo.Text = "Шаблон не принят: " + FirstLines(Issue.FormatAll(model.Issues), 2);
                    _statusLabel.Text = "Шаблон не прошёл проверку.";
                    if (!silent) ShowIssues("Шаблон не принят", model.Issues);
                    return;
                }

                _lblTemplateInfo.ForeColor = Color.ForestGreen;
                _lblTemplateInfo.Text = "Шаблон проверен. " + model.Describe().Replace(Environment.NewLine, " ").Trim();
                _statusLabel.Text = "Шаблон: " + Path.GetFileName(path) + " | " + model.Describe().Replace(Environment.NewLine, " ");
                SaveSettings();
            }
            catch (Exception ex)
            {
                _template = null;
                _lblTemplateInfo.ForeColor = Color.Firebrick;
                _lblTemplateInfo.Text = "Ошибка чтения шаблона: " + ex.Message;
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        // ------------------------------------------------------------------ folder / scan

        private void ChooseFolder()
        {
            using (FolderBrowserDialog dialog = new FolderBrowserDialog())
            {
                dialog.Description = "Папка с зональными отчётами (.docx)";
                if (Directory.Exists(_txtFolder.Text)) dialog.SelectedPath = _txtFolder.Text;
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                _txtFolder.Text = dialog.SelectedPath;
                ScanFolder();
            }
        }

        private void ScanFolder()
        {
            if (_template == null || !_template.IsValid)
            {
                MessageBox.Show(this, "Сначала выберите и проверьте утверждённый шаблон.",
                    "ТОПР — пилот", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string folder = _txtFolder.Text.Trim();
            if (!Directory.Exists(folder))
            {
                MessageBox.Show(this, "Папка не найдена: " + folder, "ТОПР — пилот",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            Dictionary<string, string[]> previous = SnapshotMapping();

            Cursor = Cursors.WaitCursor;
            try
            {
                _reports.Scan(folder, _template, _rowBindings);
                ApplyMapping(previous);
                FillReportsGrid();
                CheckReports();
                _settings.LastFolder = folder;
                SaveSettings();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Сканирование остановлено: " + ex.Message, "ТОПР — пилот",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        private Dictionary<string, string[]> SnapshotMapping()
        {
            Dictionary<string, string[]> map = new Dictionary<string, string[]>();
            for (int i = 0; i < _reports.Slots.Count; i++)
            {
                ZoneSlot s = _reports.Slots[i];
                map[s.FileName] = new string[] { s.Zone, s.Version, s.Accepted ? "1" : "0" };
            }
            return map;
        }

        private void ApplyMapping(Dictionary<string, string[]> previous)
        {
            if (previous == null) return;
            for (int i = 0; i < _reports.Slots.Count; i++)
            {
                ZoneSlot s = _reports.Slots[i];
                string[] value;
                if (!previous.TryGetValue(s.FileName, out value)) continue;
                s.Zone = value[0];
                s.Version = value[1];
                s.Accepted = value[2] == "1";
            }
        }

        private void FillReportsGrid()
        {
            _updating = true;
            try
            {
                _gridReports.Rows.Clear();
                for (int i = 0; i < _reports.Slots.Count; i++)
                {
                    ZoneSlot slot = _reports.Slots[i];
                    int index = _gridReports.Rows.Add();
                    DataGridViewRow row = _gridReports.Rows[index];

                    row.Cells["colAccepted"].Value = slot.Accepted;
                    row.Cells["colZone"].Value = slot.Zone;
                    row.Cells["colVersion"].Value = slot.Version;
                    row.Cells["colFile"].Value = slot.FileName;
                    row.Cells["colStatus"].Value = slot.StatusText;
                    row.Cells["colCells"].Value = slot.Readable
                        ? slot.Reading.Cells.Count + " поз., изолир. " + slot.Reading.IsolatedCount
                        : "—";
                    row.Tag = slot;

                    if (slot.StatusSeverity == Severity.Error) row.DefaultCellStyle.ForeColor = Color.Firebrick;
                    else if (slot.StatusSeverity == Severity.Warning) row.DefaultCellStyle.ForeColor = Color.DarkGoldenrod;
                    else row.DefaultCellStyle.ForeColor = SystemColors.ControlText;
                }
            }
            finally
            {
                _updating = false;
            }
        }

        private void OnReportsCellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (_updating || e.RowIndex < 0 || e.ColumnIndex < 0) return;

            DataGridViewRow row = _gridReports.Rows[e.RowIndex];
            ZoneSlot slot = row.Tag as ZoneSlot;
            if (slot == null) return;

            string name = _gridReports.Columns[e.ColumnIndex].Name;
            if (name == "colAccepted") slot.Accepted = Convert.ToBoolean(row.Cells[e.ColumnIndex].Value ?? false);
            else if (name == "colZone") slot.Zone = Convert.ToString(row.Cells[e.ColumnIndex].Value ?? string.Empty).Trim();
            else if (name == "colVersion") slot.Version = Convert.ToString(row.Cells[e.ColumnIndex].Value ?? string.Empty).Trim();

            _statusLabel.Text = "Сопоставление изменено: " + slot.FileName + " -> зона «" +
                                (slot.Zone.Length == 0 ? "не указана" : slot.Zone) + "»";
        }

        private void GuessZonesFromNames()
        {
            if (_reports.Slots.Count == 0) return;

            DialogResult answer = MessageBox.Show(this,
                "Имя файла — НЕ надёжный источник зоны. Заполнить зоны черновиком по первому числу в имени?" +
                Environment.NewLine + Environment.NewLine +
                "После этого обязательно проверьте каждую строку вручную.",
                "ТОПР — пилот", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (answer != DialogResult.OK) return;

            Regex digits = new Regex(@"(\d{1,4})");
            for (int i = 0; i < _reports.Slots.Count; i++)
            {
                ZoneSlot slot = _reports.Slots[i];
                if (slot.Zone.Length > 0) continue;
                Match match = digits.Match(slot.FileName);
                if (match.Success) slot.Zone = match.Groups[1].Value;
            }
            FillReportsGrid();
            _statusLabel.Text = "Зоны заполнены по именам как черновик — проверьте каждую строку.";
        }

        private void ShowSources()
        {
            ZoneSlot slot = SelectedSlot();
            if (slot == null)
            {
                MessageBox.Show(this, "Выберите строку отчёта.", "ТОПР — пилот",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (SourceForm form = new SourceForm(slot))
            {
                form.ShowDialog(this);
            }
        }

        private ZoneSlot SelectedSlot()
        {
            if (_gridReports.CurrentRow == null) return null;
            return _gridReports.CurrentRow.Tag as ZoneSlot;
        }

        private void ResolveRows()
        {
            ZoneSlot slot = SelectedSlot();
            if (slot == null || slot.Reading == null)
            {
                MessageBox.Show(this, "Выберите строку отчёта.", "ТОПР — пилот",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (slot.Reading.UnmatchedRows.Count == 0)
            {
                MessageBox.Show(this, "У этого отчёта нет неопознанных строк.", "ТОПР — пилот",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (ResolveForm form = new ResolveForm(slot, _template))
            {
                if (form.ShowDialog(this) != DialogResult.OK) return;

                foreach (KeyValuePair<string, string> pair in form.Bindings)
                {
                    _rowBindings[pair.Key] = pair.Value;
                }
            }

            Cursor = Cursors.WaitCursor;
            try
            {
                slot.Reading = ReportReader.Read(slot.FilePath, _template, _rowBindings);
                ReportSet.Describe(slot);
                FillReportsGrid();
                CheckReports();
                _statusLabel.Text = "Привязка строк применена к: " + slot.FileName;
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        private void CheckReports()
        {
            _gridReports.EndEdit();

            ValidationResult result = _reports.Validate();
            int errors = result.Issues.CountOf(Severity.Error);
            int warnings = result.Issues.CountOf(Severity.Warning);

            int accepted = result.Accepted.Count;
            _statusLabel.Text = "Файлов: " + _reports.Slots.Count + "; принято: " + accepted +
                                "; ошибок: " + errors + "; предупреждений: " + warnings +
                                (result.CanBuild ? " — можно рассчитать тестовый свод." : " — свод заблокирован.");

            if (errors > 0) ShowIssues("Проверка отчётов: есть блокирующие ошибки", result.Issues);
        }

        // ------------------------------------------------------------------ summary

        private void Calculate()
        {
            _gridReports.EndEdit();

            if (_template == null || !_template.IsValid)
            {
                MessageBox.Show(this, "Утверждённый шаблон не выбран или не прошёл проверку.",
                    "ТОПР — пилот", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string period = _txtPeriod.Text.Trim();
            if (period.Length == 0)
            {
                MessageBox.Show(this, "Укажите период (например, 2025-Q4): без него свод не идентифицируется.",
                    "ТОПР — пилот", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            ValidationResult validation = _reports.Validate();
            if (!validation.CanBuild)
            {
                ShowIssues("Свод не построен: сначала устраните ошибки сопоставления", validation.Issues);
                return;
            }

            Cursor = Cursors.WaitCursor;
            try
            {
                _summary = SummaryEngine.Build(_template, validation.Accepted, period);
                FillSummaryGrid();
                _statusLabel.Text = "ТЕСТОВЫЙ свод: " + _summary.Describe();
                _settings.Period = period;
                SaveSettings();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Расчёт остановлен: " + ex.Message, "ТОПР — пилот",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        private void FillSummaryGrid()
        {
            _updating = true;
            try
            {
                _gridSummary.Rows.Clear();
                if (_summary == null) return;

                for (int i = 0; i < _summary.Fields.Count; i++)
                {
                    FieldAggregate field = _summary.Fields[i];
                    if (field.StructuralNa && !field.HasSum) continue; // summarised separately

                    int index = _gridSummary.Rows.Add();
                    DataGridViewRow row = _gridSummary.Rows[index];
                    row.Cells["sTable"].Value = field.TableKey;
                    row.Cells["sBlock"].Value = field.Block;
                    row.Cells["sRow"].Value = field.RowDisplay;
                    row.Cells["sColumn"].Value = field.ColumnDisplay;
                    row.Cells["sSum"].Value = field.HasSum ? field.Sum.ToString() : "—";
                    row.Cells["sIncluded"].Value = field.Included.ToString();
                    row.Cells["sZeros"].Value = field.Zeros.ToString();
                    row.Cells["sEmpty"].Value = field.Empties.ToString();
                    row.Cells["sNa"].Value = field.Na.ToString();
                    row.Cells["sIsolated"].Value = field.Isolated.ToString();
                    row.Cells["sNote"].Value = field.NaReason;

                    if (!field.HasSum) row.DefaultCellStyle.ForeColor = Color.DimGray;
                    else if (field.Isolated > 0) row.DefaultCellStyle.ForeColor = Color.DarkGoldenrod;
                }
            }
            finally
            {
                _updating = false;
            }

            if (_summary != null)
            {
                int naFields = 0;
                for (int i = 0; i < _summary.Fields.Count; i++) if (_summary.Fields[i].StructuralNa) naFields++;
                _lblBanner.Text = _summary.MarkerLine + Environment.NewLine +
                                  "Позиций в бланке: " + _summary.PositionsTotal +
                                  " (счётных " + _summary.SummablePositions + ", структурно объединённых " + _summary.NaPositions +
                                  "); строк свода: " + _gridSummary.Rows.Count + ", из них структурно неприменимых: " + naFields + ".";
            }
        }

        private void ExportDocx()
        {
            if (_summary == null)
            {
                MessageBox.Show(this, "Сначала рассчитайте тестовый свод.", "ТОПР — пилот",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (SaveFileDialog dialog = new SaveFileDialog())
            {
                dialog.Title = "Куда сохранить тестовый свод (копия шаблона)";
                dialog.Filter = "Документ Word (*.docx)|*.docx";
                dialog.FileName = "ТЕСТОВЫЙ_СВОД_" + SafeName(_summary.Period) + ".docx";
                if (dialog.ShowDialog(this) != DialogResult.OK) return;

                List<string> sources = new List<string>();
                for (int i = 0; i < _reports.Slots.Count; i++) sources.Add(_reports.Slots[i].FilePath);

                Cursor = Cursors.WaitCursor;
                ExportResult result;
                try
                {
                    result = DocxExporter.ExportSummary(_template.Path, _summary, dialog.FileName, sources);
                }
                finally
                {
                    Cursor = Cursors.Default;
                }

                if (!result.Ok)
                {
                    MessageBox.Show(this, "Экспорт не выполнен: " + result.Error, "ТОПР — пилот",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                _statusLabel.Text = "DOCX записан: " + dialog.FileName + " (полей: " + result.Written + ")";
                MessageBox.Show(this,
                    "Файл записан: " + dialog.FileName + Environment.NewLine + Environment.NewLine +
                    "Заполнено числовых позиций: " + result.Written + Environment.NewLine +
                    "Служебные строки, шапки и раздел 3.2 не изменялись." + Environment.NewLine + Environment.NewLine +
                    "Это ТЕСТОВЫЙ свод: карта аддитивности не утверждена, официальным отчётом он не является.",
                    "ТОПР — пилот", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void ExportCsv()
        {
            if (_summary == null)
            {
                MessageBox.Show(this, "Сначала рассчитайте тестовый свод.", "ТОПР — пилот",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (SaveFileDialog dialog = new SaveFileDialog())
            {
                dialog.Title = "CSV протокол (необязательно)";
                dialog.Filter = "CSV (*.csv)|*.csv";
                dialog.FileName = "ПРОТОКОЛ_" + SafeName(_summary.Period) + ".csv";
                if (dialog.ShowDialog(this) != DialogResult.OK) return;

                string error;
                bool ok = CsvProtocol.Write(dialog.FileName, _summary, _reports, out error);
                if (!ok)
                {
                    MessageBox.Show(this, "CSV не записан: " + error, "ТОПР — пилот",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                string mappingPath = Path.ChangeExtension(dialog.FileName, ".mapping.tsv");
                string mappingError;
                ReportSet.SaveMapping(mappingPath, _reports, out mappingError);

                _statusLabel.Text = "Протокол записан: " + dialog.FileName;
                MessageBox.Show(this,
                    "Протокол: " + dialog.FileName + Environment.NewLine +
                    "Сопоставление зон: " + mappingPath + Environment.NewLine + Environment.NewLine +
                    "Протокол помечен как тестовый и не заменяет официальную отчётность.",
                    "ТОПР — пилот", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        // ------------------------------------------------------------------ helpers

        private static string SafeName(string value)
        {
            if (string.IsNullOrEmpty(value)) return "period";
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (char.IsLetterOrDigit(c) || c == '-' || c == '_') sb.Append(c);
                else sb.Append('_');
            }
            return sb.ToString();
        }

        private static string FirstLines(string text, int lines)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            string[] parts = text.Replace("\r", string.Empty).Split(new char[] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < parts.Length && i < lines; i++)
            {
                if (i > 0) sb.Append(" | ");
                sb.Append(parts[i]);
            }
            return sb.ToString();
        }

        private void ShowIssues(string title, IEnumerable<Issue> issues)
        {
            StringBuilder sb = new StringBuilder();
            int count = 0;
            int total = 0;
            if (issues != null)
            {
                foreach (Issue issue in issues)
                {
                    total++;
                    if (count >= 25) continue;
                    sb.AppendLine("[" + issue.Severity.ToString().ToUpperInvariant() + "] " + issue.Code + ": " + issue.Message);
                    count++;
                }
            }

            if (total == 0) sb.AppendLine("Замечаний нет.");
            if (total > count) sb.AppendLine("… ещё " + (total - count) + " записей (полный список — в CSV протоколе).");

            MessageBox.Show(this, sb.ToString(), title, MessageBoxButtons.OK,
                total == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            SaveSettings();
            base.OnFormClosing(e);
        }
    }
}
