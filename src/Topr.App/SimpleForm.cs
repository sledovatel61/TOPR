using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using Topr.Core;

namespace Topr.App
{
    /// <summary>
    /// The everyday screen: choose the period, put the reports in the folder, press «Свести отчёт».
    /// Layout is fixed for 800x600 at 100% scaling. The detailed screen (MainForm) opens by a small link.
    /// The folder is remembered per period (half-year or year) between launches.
    /// </summary>
    public sealed class SimpleForm : Form
    {
        private readonly PeriodFolderStore _store;
        private readonly Label _lblFolder;
        private readonly Label _lblStatus;
        private readonly Label _lblTemplate;
        private readonly ComboBox _cmbPeriod;
        private readonly Button _btnPick;
        private readonly LinkLabel _linkReset;
        private readonly LinkLabel _linkTemplate;
        private readonly LinkLabel _linkOutput;
        private readonly LinkLabel _linkDetailed;
        private readonly Button _btnOpenFolder;
        private readonly Button _btnRun;
        private readonly Button _btnOpenSummary;
        private readonly CheckBox _chkFilled;
        private readonly ListView _list;

        private string _inputFolder = string.Empty;
        private string _outputFolder = string.Empty;
        private string _template = string.Empty;
        private string _lastOutput = string.Empty;
        private bool _cliInput;     // --input given: applies to this session only, never saved
        private bool _cliOutput;    // --output given: applies to this session only
        private bool _loading;
        private readonly List<string> _excludeIsolated = new List<string>();   // --exclude-isolated, this session only

        public SimpleForm(QuickArgs args)
        {
            if (args == null) args = new QuickArgs();
            _excludeIsolated.AddRange(args.ExcludeIsolated);
            _loading = true;
            _store = new PeriodFolderStore(PeriodFolderStore.DefaultPath);

            Text = "ТОПР — сведение отчётов";
            ClientSize = new Size(800, 600);
            FormBorderStyle = FormBorderStyle.FixedSingle;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            AutoScaleMode = AutoScaleMode.Dpi;
            AutoScaleDimensions = new SizeF(96F, 96F);
            Font = new Font("Segoe UI", 9F);

            Label title = MakeLabel("Сведение отчётов ТОПР", 30, 18, 740, 44, 20F, FontStyle.Bold);
            Label hint = MakeLabel("1. Выберите период.   2. Положите отчёты в папку.   3. Нажмите «Свести отчёт».",
                                   30, 64, 740, 22, 9.5F, FontStyle.Regular);
            hint.ForeColor = Color.DimGray;

            Label lblPeriod = MakeLabel("Период:", 30, 110, 90, 26, 11F, FontStyle.Regular);

            _cmbPeriod = new ComboBox();
            _cmbPeriod.SetBounds(125, 106, 300, 30);
            _cmbPeriod.Font = new Font("Segoe UI", 11F);
            _cmbPeriod.DropDownStyle = ComboBoxStyle.DropDown;
            DateTime now = DateTime.Now;
            foreach (string preset in QuickRun.PeriodPresets(now)) _cmbPeriod.Items.Add(preset);
            _cmbPeriod.Text = QuickRun.HalfYearLabel(now);

            Label lblFolderCaption = MakeLabel("Папка отчётов:", 30, 152, 140, 22, 9F, FontStyle.Regular);
            _lblFolder = MakeLabel(string.Empty, 170, 152, 350, 22, 9F, FontStyle.Regular);
            _lblFolder.AutoEllipsis = true;

            _btnPick = new Button();
            _btnPick.SetBounds(530, 148, 140, 28);
            _btnPick.Text = "Выбрать папку…";
            _btnPick.Font = new Font("Segoe UI", 9F, FontStyle.Regular);
            _btnPick.FlatStyle = FlatStyle.System;

            _linkReset = MakeLink("по умолчанию", 676, 152, 94, 22, 8.5F);
            _linkReset.Visible = false;

            _btnOpenFolder = new Button();
            _btnOpenFolder.SetBounds(30, 186, 740, 52);
            _btnOpenFolder.Text = "Открыть папку отчётов";
            _btnOpenFolder.Font = new Font("Segoe UI", 12F, FontStyle.Regular);
            _btnOpenFolder.FlatStyle = FlatStyle.System;

            _btnRun = new Button();
            _btnRun.SetBounds(30, 250, 740, 76);
            _btnRun.Text = "Свести отчёт";
            _btnRun.Font = new Font("Segoe UI", 17F, FontStyle.Bold);
            _btnRun.FlatStyle = FlatStyle.Flat;
            _btnRun.BackColor = Color.FromArgb(0, 103, 192);
            _btnRun.ForeColor = Color.White;
            _btnRun.FlatAppearance.BorderSize = 0;

            _lblStatus = MakeLabel("Выберите период и положите отчёты в папку.", 30, 340, 740, 28, 11F, FontStyle.Bold);
            _lblStatus.AutoEllipsis = true;

            _btnOpenSummary = new Button();
            _btnOpenSummary.SetBounds(30, 374, 740, 44);
            _btnOpenSummary.Text = "Открыть свод";
            _btnOpenSummary.Font = new Font("Segoe UI", 11F, FontStyle.Regular);
            _btnOpenSummary.FlatStyle = FlatStyle.System;
            _btnOpenSummary.Visible = false;

            // The one explicit choice of the simple screen: a test summary from the filled cells only.
            // Off by default: an empty cell blocks the summary until someone decides.
            _chkFilled = new CheckBox();
            _chkFilled.SetBounds(30, 530, 740, 22);
            _chkFilled.Text = "Свести по заполненным ячейкам: пустые не считаются нулём; свод НЕПОЛНЫЙ, рядом протокол";
            _chkFilled.Font = new Font("Segoe UI", 8.5F, FontStyle.Regular);
            _chkFilled.Checked = false;

            _list = new ListView();
            _list.SetBounds(30, 426, 740, 100);
            _list.View = View.Details;
            _list.FullRowSelect = true;
            _list.GridLines = true;
            _list.HeaderStyle = ColumnHeaderStyle.Nonclickable;
            _list.Columns.Add("Файл", 180);
            _list.Columns.Add("Что", 300);
            _list.Columns.Add("Что сделать", 240);

            _lblTemplate = MakeLabel(string.Empty, 30, 556, 370, 22, 8.5F, FontStyle.Regular);
            _lblTemplate.AutoEllipsis = true;
            _linkTemplate = MakeLink("выбрать бланк…", 404, 556, 110, 22, 8.5F);
            _linkOutput = MakeLink("папка результатов", 520, 556, 120, 22, 8.5F);
            _linkDetailed = MakeLink("Разобрать проблему", 650, 556, 120, 22, 8.5F);

            Controls.Add(title);
            Controls.Add(hint);
            Controls.Add(lblPeriod);
            Controls.Add(_cmbPeriod);
            Controls.Add(lblFolderCaption);
            Controls.Add(_lblFolder);
            Controls.Add(_btnPick);
            Controls.Add(_linkReset);
            Controls.Add(_btnOpenFolder);
            Controls.Add(_btnRun);
            Controls.Add(_lblStatus);
            Controls.Add(_btnOpenSummary);
            Controls.Add(_chkFilled);
            Controls.Add(_list);
            Controls.Add(_lblTemplate);
            Controls.Add(_linkTemplate);
            Controls.Add(_linkOutput);
            Controls.Add(_linkDetailed);

            // Command line only pre-fills the fields. --input and --output apply to this session and are not saved.
            if (!string.IsNullOrEmpty(args.Period)) _cmbPeriod.Text = args.Period.Trim();
            if (!string.IsNullOrEmpty(args.Input))
            {
                _inputFolder = FullOrSelf(args.Input);
                _cliInput = true;
            }
            if (!string.IsNullOrEmpty(args.Output))
            {
                _outputFolder = FullOrSelf(args.Output);
                _cliOutput = true;
            }
            _template = ResolveTemplate(args.Template);
            _loading = false;

            RefreshFolders();
            UpdateTemplateLine(!string.IsNullOrEmpty(args.Template));

            _cmbPeriod.TextChanged += delegate { OnPeriodChanged(); };
            _cmbPeriod.Leave += delegate { EnsureFolder(_inputFolder); EnsureFolder(_outputFolder); };
            _btnPick.Click += OnPickFolder;
            _linkReset.LinkClicked += OnResetFolder;
            _linkTemplate.LinkClicked += OnPickTemplate;
            _linkOutput.LinkClicked += delegate { OpenFolder(_outputFolder); };
            _linkDetailed.LinkClicked += delegate { new MainForm().Show(this); };
            _btnOpenFolder.Click += delegate { OpenFolder(_inputFolder); };
            _btnRun.Click += OnRun;
            _btnOpenSummary.Click += OnOpenSummary;
            _list.MouseDoubleClick += OnListDoubleClick;

            Load += delegate
            {
                EnsureFolder(_inputFolder);
                EnsureFolder(_outputFolder);
            };
        }

        // ------------------------------------------------------------------ period and folders

        private string CurrentPeriod()
        {
            string text = _cmbPeriod.Text == null ? string.Empty : _cmbPeriod.Text.Trim();
            return text.Length == 0 ? QuickRun.HalfYearLabel(DateTime.Now) : text;
        }

        private void OnPeriodChanged()
        {
            if (_loading) return;
            RefreshFolders();
            ResetResult("Нажмите «Свести отчёт», когда отчёты лежат в папке.");
        }

        /// <summary>
        /// Input folder: the one remembered for this period, otherwise the default one for the period.
        /// The command-line folder, when given, stays for the whole session.
        /// Folders are created when first needed (see EnsureFolder), not on every keystroke.
        /// </summary>
        private void RefreshFolders()
        {
            string period = CurrentPeriod();
            if (!_cliInput)
            {
                string saved = _store.Get(period);
                _inputFolder = string.IsNullOrEmpty(saved) ? QuickRun.DefaultInputFolder(period) : saved;
            }
            if (!_cliOutput) _outputFolder = QuickRun.DefaultOutputFolder(period);
            _lblFolder.Text = _inputFolder;
            UpdateFolderControls();
        }

        private void UpdateFolderControls()
        {
            _linkReset.Visible = !_cliInput && !string.IsNullOrEmpty(_store.Get(CurrentPeriod()));
        }

        /// <summary>
        /// «Выбрать папку…»: the system dialog starts in the current folder. Cancel changes nothing.
        /// A chosen folder is remembered for this period.
        /// </summary>
        private void OnPickFolder(object sender, EventArgs e)
        {
            string period = CurrentPeriod();
            string picked = FolderPicker.Pick(this, _inputFolder, "Папка отчётов: " + period);
            if (string.IsNullOrEmpty(picked)) return;   // cancelled: keep the current folder and what is saved

            _inputFolder = picked;
            _cliInput = false;
            bool saved = _store.Set(period, picked);
            _lblFolder.Text = _inputFolder;
            UpdateFolderControls();
            ResetResult(saved
                ? "Папка выбрана и запомнена для периода. Нажмите «Свести отчёт»."
                : "Папка выбрана, но запомнить её не удалось. Она будет действовать до закрытия программы.");
        }

        private void OnResetFolder(object sender, LinkLabelLinkClickedEventArgs e)
        {
            string period = CurrentPeriod();
            _store.Remove(period);
            _cliInput = false;
            RefreshFolders();
            ResetResult("Папка периода по умолчанию. Нажмите «Свести отчёт».");
        }

        // ------------------------------------------------------------------ template

        /// <summary>The blank: the command-line one if given and present, otherwise the one next to the program.</summary>
        private static string ResolveTemplate(string fromArgs)
        {
            if (!string.IsNullOrEmpty(fromArgs) && File.Exists(fromArgs)) return FullOrSelf(fromArgs);
            string next = QuickRun.TemplateNextToProgram();
            return File.Exists(next) ? next : string.Empty;
        }

        private void UpdateTemplateLine(bool fromArgsMissing)
        {
            if (!string.IsNullOrEmpty(_template))
            {
                _lblTemplate.Text = "Бланк: " + Path.GetFileName(_template);
                _linkTemplate.Visible = false;
                return;
            }
            _lblTemplate.Text = fromArgsMissing
                ? "Бланк из командной строки не найден."
                : "Бланк TOPR-template-zero.docx не найден рядом с программой.";
            _linkTemplate.Visible = true;
        }

        private void OnPickTemplate(object sender, LinkLabelLinkClickedEventArgs e)
        {
            using (OpenFileDialog dialog = new OpenFileDialog())
            {
                dialog.Title = "Бланк TOPR-template-zero.docx";
                dialog.Filter = "Документ Word (*.docx)|*.docx";
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                _template = dialog.FileName;
            }
            UpdateTemplateLine(false);
        }

        // ------------------------------------------------------------------ run

        private void OnRun(object sender, EventArgs e)
        {
            SetBusy(true);
            try
            {
                if (!EnsureFolder(_inputFolder))
                {
                    ShowResult(Blocked("папка отчётов не создана: " + _inputFolder, "выберите другую папку"));
                    return;
                }
                EnsureFolder(_outputFolder);

                QuickRunRequest request = new QuickRunRequest();
                request.TemplatePath = _template ?? string.Empty;
                request.InputFolder = _inputFolder;
                request.OutputFolder = _outputFolder;
                request.PeriodLabel = CurrentPeriod();
                request.FilledCellsOnly = _chkFilled.Checked;
                for (int x = 0; x < _excludeIsolated.Count; x++) request.ExcludedIsolated.Add(_excludeIsolated[x]);

                QuickRunResult result = QuickRun.Run(request);

                // A single unconfirmed number that is the only thing blocking: the operator may confirm exactly its field.
                // The confirmation applies to this run only and is never remembered for other files.
                if (!result.Built && result.BlockingIsolated.Count > 0 && !result.HasOtherBlocks)
                {
                    if (AskIsolatedExclusion(this, result.BlockingIsolated))
                    {
                        for (int x = 0; x < result.BlockingIsolated.Count; x++)
                        {
                            request.ExcludedIsolated.Add(result.BlockingIsolated[x].Signature);
                        }
                        result = QuickRun.Run(request);
                    }
                }

                ShowResult(result);
            }
            catch (Exception ex)
            {
                ShowResult(Blocked("непредвиденная ошибка: " + ex.Message, "исходные файлы не изменены; сообщите разработчику"));
            }
            finally
            {
                SetBusy(false);
            }
        }

        /// <summary>
        /// Shows the unconfirmed numbers with their file and row, and asks: return to correct the reports, or make an
        /// incomplete test summary that leaves out exactly these fields. Returns true only for the second choice.
        /// </summary>
        private static bool AskIsolatedExclusion(IWin32Window owner, List<IsolatedCell> items)
        {
            System.Text.StringBuilder text = new System.Text.StringBuilder();
            text.AppendLine("Найдено число, которое нельзя отнести ни к одной графе бланка.");
            text.AppendLine("Оно не присвоено графе и не суммируется.");
            text.AppendLine();
            for (int i = 0; i < items.Count && i < 8; i++)
            {
                text.AppendLine("Файл: " + items[i].FileName);
                text.AppendLine("   строка «" + items[i].RowDisplay + "», колонка " + (items[i].Column + 1).ToString() +
                                ", значение «" + items[i].Raw + "»");
            }
            if (items.Count > 8) text.AppendLine("и ещё позиций: " + (items.Count - 8).ToString());
            text.AppendLine();
            text.AppendLine("«Создать неполный свод» соберёт тестовый свод, в котором эти позиции исключены.");
            text.AppendLine("Свод будет помечен НЕПОЛНЫЙ, в протоколе будет указано исключение.");
            text.AppendLine("Другие поля и файлы не исключаются. «Вернуться» — исправить отчёты.");

            using (Form dialog = new Form())
            {
                dialog.Text = "ТОПР: число вне граф бланка";
                dialog.FormBorderStyle = FormBorderStyle.FixedDialog;
                dialog.StartPosition = FormStartPosition.CenterParent;
                dialog.MaximizeBox = false;
                dialog.MinimizeBox = false;
                dialog.ShowInTaskbar = false;
                dialog.ClientSize = new Size(640, 330);

                Label body = new Label();
                body.Text = text.ToString();
                body.SetBounds(16, 16, 608, 260);

                Button back = new Button();
                back.Text = "Вернуться";
                back.DialogResult = DialogResult.Cancel;
                back.SetBounds(330, 286, 120, 30);

                Button make = new Button();
                make.Text = "Создать неполный свод";
                make.DialogResult = DialogResult.OK;
                make.SetBounds(460, 286, 164, 30);

                dialog.Controls.Add(body);
                dialog.Controls.Add(back);
                dialog.Controls.Add(make);
                dialog.AcceptButton = make;
                dialog.CancelButton = back;

                return dialog.ShowDialog(owner) == DialogResult.OK;
            }
        }

        private static QuickRunResult Blocked(string problem, string action)
        {
            QuickRunResult result = new QuickRunResult();
            QuickProblem item = new QuickProblem();
            item.Problem = problem;
            item.Action = action;
            result.Problems.Add(item);
            result.StatusLine = "Свод не создан. Исправьте по списку и нажмите «Свести отчёт» снова.";
            return result;
        }

        private void ShowResult(QuickRunResult result)
        {
            _list.BeginUpdate();
            _list.Items.Clear();

            if (result.Built)
            {
                _lblStatus.Text = result.StatusLine;
                _lblStatus.ForeColor = Color.DarkGreen;
                _list.Columns[1].Text = "Что";
                for (int i = 0; i < result.Sources.Count; i++)
                {
                    AddRow(result.Sources[i].FileName, "включён как «" + result.Sources[i].Label + "»", string.Empty);
                }
                AddRow("свод", result.OutputPath, string.Empty);
                if (!string.IsNullOrEmpty(result.ProtocolPath)) AddRow("протокол", result.ProtocolPath, string.Empty);
                _lastOutput = result.OutputPath;
                _btnOpenSummary.Visible = true;
            }
            else
            {
                _lblStatus.Text = string.IsNullOrEmpty(result.StatusLine)
                    ? "Свод не создан."
                    : result.StatusLine;
                _lblStatus.ForeColor = Color.DarkRed;
                _list.Columns[1].Text = "Что (двойной щелчок — подробности)";
                for (int i = 0; i < result.Problems.Count; i++)
                {
                    QuickProblem p = result.Problems[i];
                    AddRow(string.IsNullOrEmpty(p.FileName) ? "(папка или бланк)" : p.FileName, p.Problem, p.Action).Tag = p;
                }
                _lastOutput = string.Empty;
                _btnOpenSummary.Visible = false;
            }
            _list.EndUpdate();
        }

        private ListViewItem AddRow(string first, string second, string third)
        {
            ListViewItem item = new ListViewItem(first);
            item.SubItems.Add(second);
            item.SubItems.Add(third);
            _list.Items.Add(item);
            return item;
        }

        /// <summary>Double-click on a blocking line: its full text, its place in the file, and the way to find it.</summary>
        private void OnListDoubleClick(object sender, MouseEventArgs e)
        {
            ListViewItem item = _list.GetItemAt(e.X, e.Y);
            QuickProblem problem = item == null ? null : item.Tag as QuickProblem;
            if (problem == null) return;
            ProblemForm.ShowProblem(this, problem, _inputFolder);
        }

        private void ResetResult(string status)
        {
            _list.Items.Clear();
            _list.Columns[1].Text = "Что";
            _lastOutput = string.Empty;
            _btnOpenSummary.Visible = false;
            _lblStatus.Text = status;
            _lblStatus.ForeColor = SystemColors.ControlText;
        }

        private void SetBusy(bool busy)
        {
            _btnRun.Enabled = !busy;
            _btnOpenFolder.Enabled = !busy;
            _btnPick.Enabled = !busy;
            Cursor = busy ? Cursors.WaitCursor : Cursors.Default;
            if (busy)
            {
                _lblStatus.Text = "Сканирую папку…";
                _lblStatus.ForeColor = SystemColors.ControlText;
            }
        }

        private void OnOpenSummary(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(_lastOutput) || !File.Exists(_lastOutput))
            {
                _lblStatus.Text = "Файл свода не найден. Откройте папку результатов.";
                _lblStatus.ForeColor = Color.DarkRed;
                return;
            }
            try
            {
                Process.Start(_lastOutput);
            }
            catch (Exception)
            {
                // Word may be absent: the summary is saved anyway, so open the folder instead.
                MessageBox.Show(this,
                    "Свод сохранён, но открыть его здесь не удалось." + Environment.NewLine +
                    _lastOutput + Environment.NewLine + Environment.NewLine +
                    "Откройте файл из папки результатов.",
                    "ТОПР", MessageBoxButtons.OK, MessageBoxIcon.Information);
                OpenFolder(Path.GetDirectoryName(_lastOutput));
            }
        }

        // ------------------------------------------------------------------ helpers

        private static bool EnsureFolder(string path)
        {
            if (string.IsNullOrEmpty(path)) return false;
            try
            {
                Directory.CreateDirectory(path);
                return true;
            }
            catch (Exception)
            {
                return false;
            }
        }

        /// <summary>«Открыть папку отчётов»: always opens the current input folder, creating it first if needed.</summary>
        private void OpenFolder(string path)
        {
            if (!EnsureFolder(path))
            {
                _lblStatus.Text = "Не удалось открыть папку: " + path;
                _lblStatus.ForeColor = Color.DarkRed;
                return;
            }
            try
            {
                Process.Start("explorer.exe", "\"" + path + "\"");
            }
            catch (Exception)
            {
                _lblStatus.Text = "Не удалось открыть папку: " + path;
                _lblStatus.ForeColor = Color.DarkRed;
            }
        }

        private static string FullOrSelf(string path)
        {
            try
            {
                return Path.GetFullPath(path);
            }
            catch (Exception)
            {
                return path;
            }
        }

        private static Label MakeLabel(string text, int x, int y, int w, int h, float size, FontStyle style)
        {
            Label label = new Label();
            label.Text = text;
            label.SetBounds(x, y, w, h);
            label.Font = new Font("Segoe UI", size, style);
            label.TextAlign = ContentAlignment.MiddleLeft;
            return label;
        }

        private static LinkLabel MakeLink(string text, int x, int y, int w, int h, float size)
        {
            LinkLabel link = new LinkLabel();
            link.Text = text;
            link.SetBounds(x, y, w, h);
            link.Font = new Font("Segoe UI", size, FontStyle.Regular);
            link.TextAlign = ContentAlignment.MiddleLeft;
            link.LinkColor = Color.FromArgb(96, 96, 96);
            return link;
        }
    }
}
