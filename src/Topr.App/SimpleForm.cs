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
    /// </summary>
    public sealed class SimpleForm : Form
    {
        private readonly Label _lblPeriod;
        private readonly Label _lblFolderCaption;
        private readonly Label _lblFolder;
        private readonly Label _lblStatus;
        private readonly Label _lblTemplate;
        private readonly ComboBox _cmbPeriod;
        private readonly LinkLabel _linkOtherFolder;
        private readonly LinkLabel _linkTemplate;
        private readonly LinkLabel _linkOutput;
        private readonly LinkLabel _linkDetailed;
        private readonly Button _btnOpenFolder;
        private readonly Button _btnRun;
        private readonly Button _btnOpenSummary;
        private readonly ListView _list;

        private string _inputFolder = string.Empty;
        private string _outputFolder = string.Empty;
        private string _template = string.Empty;
        private string _lastOutput = string.Empty;
        private bool _customInput;
        private bool _customOutput;
        private bool _loading;

        public SimpleForm(QuickArgs args)
        {
            if (args == null) args = new QuickArgs();
            _loading = true;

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

            _lblPeriod = MakeLabel("Период:", 30, 110, 90, 26, 11F, FontStyle.Regular);

            _cmbPeriod = new ComboBox();
            _cmbPeriod.SetBounds(125, 106, 300, 30);
            _cmbPeriod.Font = new Font("Segoe UI", 11F);
            _cmbPeriod.DropDownStyle = ComboBoxStyle.DropDown;
            DateTime now = DateTime.Now;
            DateTime cursor = new DateTime(now.Year, ((now.Month - 1) / 3) * 3 + 1, 1);
            for (int i = 0; i < 4; i++)
            {
                _cmbPeriod.Items.Add(QuickRun.QuarterLabel(cursor));
                cursor = cursor.AddMonths(-3);
            }
            _cmbPeriod.Text = QuickRun.QuarterLabel(now);

            _lblFolderCaption = MakeLabel("Папка отчётов:", 30, 152, 140, 22, 9F, FontStyle.Regular);
            _lblFolder = MakeLabel(string.Empty, 170, 152, 490, 22, 9F, FontStyle.Regular);
            _lblFolder.AutoEllipsis = true;
            _linkOtherFolder = MakeLink("другая папка…", 664, 152, 106, 22, 8.5F);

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

            _list = new ListView();
            _list.SetBounds(30, 426, 740, 118);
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
            Controls.Add(_lblPeriod);
            Controls.Add(_cmbPeriod);
            Controls.Add(_lblFolderCaption);
            Controls.Add(_lblFolder);
            Controls.Add(_linkOtherFolder);
            Controls.Add(_btnOpenFolder);
            Controls.Add(_btnRun);
            Controls.Add(_lblStatus);
            Controls.Add(_btnOpenSummary);
            Controls.Add(_list);
            Controls.Add(_lblTemplate);
            Controls.Add(_linkTemplate);
            Controls.Add(_linkOutput);
            Controls.Add(_linkDetailed);

            // Command line only pre-fills the fields.
            if (!string.IsNullOrEmpty(args.Period)) _cmbPeriod.Text = args.Period.Trim();
            _template = ResolveTemplate(args.Template);
            _loading = false;

            RefreshFolders(false);
            if (!string.IsNullOrEmpty(args.Input))
            {
                _inputFolder = FullOrSelf(args.Input);
                _customInput = true;
                _lblFolder.Text = _inputFolder;
            }
            if (!string.IsNullOrEmpty(args.Output))
            {
                _outputFolder = FullOrSelf(args.Output);
                _customOutput = true;
            }
            UpdateTemplateLine(!string.IsNullOrEmpty(args.Template));
            UpdateFolderLinks();

            _cmbPeriod.TextChanged += delegate { OnPeriodChanged(); };
            _cmbPeriod.Leave += delegate { EnsureFolder(_inputFolder); EnsureFolder(_outputFolder); };
            _linkOtherFolder.LinkClicked += OnOtherFolder;
            _linkTemplate.LinkClicked += OnPickTemplate;
            _linkOutput.LinkClicked += delegate { OpenFolder(_outputFolder); };
            _linkDetailed.LinkClicked += delegate { new MainForm().Show(this); };
            _btnOpenFolder.Click += delegate { OpenFolder(_inputFolder); };
            _btnRun.Click += OnRun;
            _btnOpenSummary.Click += OnOpenSummary;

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
            return text.Length == 0 ? QuickRun.QuarterLabel(DateTime.Now) : text;
        }

        private void OnPeriodChanged()
        {
            if (_loading) return;
            RefreshFolders(true);
            ResetResult("Нажмите «Свести отчёт», когда отчёты лежат в папке.");
        }

        /// <summary>Recalculates the default folders for the current period. Folders are created when first needed.</summary>
        private void RefreshFolders(bool keepCustom)
        {
            string period = CurrentPeriod();
            if (!_customInput || !keepCustom) _inputFolder = QuickRun.DefaultInputFolder(period);
            if (!_customOutput || !keepCustom) _outputFolder = QuickRun.DefaultOutputFolder(period);
            _lblFolder.Text = _inputFolder;
        }

        private void UpdateFolderLinks()
        {
            _linkOtherFolder.Text = _customInput ? "папка периода" : "другая папка…";
        }

        private void OnOtherFolder(object sender, LinkLabelLinkClickedEventArgs e)
        {
            if (_customInput)
            {
                _customInput = false;
                RefreshFolders(false);
            }
            else
            {
                using (FolderBrowserDialog dialog = new FolderBrowserDialog())
                {
                    dialog.Description = "Папка с отчётами (*.docx)";
                    dialog.ShowNewFolderButton = true;
                    if (dialog.ShowDialog(this) != DialogResult.OK) return;
                    _inputFolder = dialog.SelectedPath;
                    _customInput = true;
                    _lblFolder.Text = _inputFolder;
                }
            }
            UpdateFolderLinks();
            ResetResult("Нажмите «Свести отчёт», когда отчёты лежат в папке.");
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

                ShowResult(QuickRun.Run(request));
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
                for (int i = 0; i < result.Sources.Count; i++)
                {
                    AddRow(result.Sources[i].FileName, "включён как «" + result.Sources[i].Label + "»", string.Empty);
                }
                AddRow("свод", result.OutputPath, string.Empty);
                _lastOutput = result.OutputPath;
                _btnOpenSummary.Visible = true;
            }
            else
            {
                _lblStatus.Text = string.IsNullOrEmpty(result.StatusLine)
                    ? "Свод не создан."
                    : result.StatusLine;
                _lblStatus.ForeColor = Color.DarkRed;
                for (int i = 0; i < result.Problems.Count; i++)
                {
                    QuickProblem p = result.Problems[i];
                    AddRow(string.IsNullOrEmpty(p.FileName) ? "(папка или бланк)" : p.FileName, p.Problem, p.Action);
                }
                _lastOutput = string.Empty;
                _btnOpenSummary.Visible = false;
            }
            _list.EndUpdate();
        }

        private void AddRow(string first, string second, string third)
        {
            ListViewItem item = new ListViewItem(first);
            item.SubItems.Add(second);
            item.SubItems.Add(third);
            _list.Items.Add(item);
        }

        private void ResetResult(string status)
        {
            _list.Items.Clear();
            _lastOutput = string.Empty;
            _btnOpenSummary.Visible = false;
            _lblStatus.Text = status;
            _lblStatus.ForeColor = SystemColors.ControlText;
        }

        private void SetBusy(bool busy)
        {
            _btnRun.Enabled = !busy;
            _btnOpenFolder.Enabled = !busy;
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
