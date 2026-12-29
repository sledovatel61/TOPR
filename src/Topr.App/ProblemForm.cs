using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;
using Topr.Core;

namespace Topr.App
{
    /// <summary>
    /// The full text of one blocking problem and where it is in the report: the file, the table, row and cell as Word
    /// counts them, the text to search for with Ctrl+F, and the page only when Word confirms the place.
    /// Nothing here edits the report: «Открыть исходный отчёт» only opens it.
    /// </summary>
    internal sealed class ProblemForm : Form
    {
        private readonly string _path;
        private readonly SourceRef _where;
        private readonly Label _status;
        private readonly Button _btnOpen;
        private readonly Button _btnWord;

        private ProblemForm(QuickProblem problem, string path)
        {
            _path = path;
            _where = problem.Where;
            bool fileExists = path.Length > 0 && File.Exists(path);

            Text = "ТОПР: подробности проблемы";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            ClientSize = new Size(680, 430);
            Font = new Font("Segoe UI", 9F);

            TextBox details = new TextBox();
            details.Multiline = true;
            details.ReadOnly = true;
            details.ScrollBars = ScrollBars.Vertical;
            details.SetBounds(16, 16, 648, 216);
            details.Text = BuildText(problem);

            Label lblFind = new Label();
            lblFind.Text = "Текст для поиска Ctrl+F (выделите и скопируйте):";
            lblFind.SetBounds(16, 244, 648, 20);

            TextBox find = new TextBox();
            find.ReadOnly = true;
            find.SetBounds(16, 266, 648, 24);
            find.Text = _where == null || _where.Table <= 0 ? "(нет подписи для поиска)" : _where.FindText();

            Label lblHint = new Label();
            lblHint.Text = "Страница указывается только по данным Word («Найти в Word»). Без Word страница не определяется.";
            lblHint.SetBounds(16, 294, 648, 20);
            lblHint.ForeColor = SystemColors.GrayText;

            _btnOpen = new Button();
            _btnOpen.Text = "Открыть исходный отчёт";
            _btnOpen.SetBounds(16, 324, 200, 32);
            _btnOpen.Enabled = fileExists;
            _btnOpen.Click += OnOpen;

            _btnWord = new Button();
            _btnWord.Text = "Найти в Word";
            _btnWord.SetBounds(226, 324, 160, 32);
            _btnWord.Enabled = fileExists && _where != null && _where.Table > 0;
            _btnWord.Click += OnFindInWord;

            Button close = new Button();
            close.Text = "Закрыть";
            close.DialogResult = DialogResult.Cancel;
            close.SetBounds(520, 324, 144, 32);
            CancelButton = close;

            _status = new Label();
            _status.SetBounds(16, 366, 648, 50);
            _status.Text = fileExists
                ? string.Empty
                : (problem.FileName.Length == 0
                    ? "Проблема не относится к отдельному файлу."
                    : "Файл не найден в папке отчётов: откройте папку и проверьте имя.");

            Controls.Add(details);
            Controls.Add(lblFind);
            Controls.Add(find);
            Controls.Add(lblHint);
            Controls.Add(_btnOpen);
            Controls.Add(_btnWord);
            Controls.Add(close);
            Controls.Add(_status);
        }

        /// <summary>Shows the full text of a problem next to its file. Owner is the window that asked.</summary>
        public static void ShowProblem(IWin32Window owner, QuickProblem problem, string inputFolder)
        {
            string path = string.Empty;
            if (problem.FileName.Length > 0 && !string.IsNullOrEmpty(inputFolder))
            {
                path = Path.Combine(inputFolder, problem.FileName);
            }
            using (ProblemForm form = new ProblemForm(problem, path))
            {
                form.ShowDialog(owner);
            }
        }

        private static string BuildText(QuickProblem problem)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("Файл: " + (problem.FileName.Length == 0 ? "(папка или бланк)" : problem.FileName));
            sb.AppendLine();
            sb.AppendLine("Проблема: " + problem.Problem);
            if (problem.Action.Length > 0) sb.AppendLine("Что сделать: " + problem.Action);
            sb.AppendLine();

            SourceRef where = problem.Where;
            if (where == null || where.Table <= 0)
            {
                sb.AppendLine("Где в файле: координата не определена. Проблема относится к файлу целиком или к составу бланка.");
            }
            else
            {
                sb.AppendLine("Где в файле: " + where.Describe());
                if (where.Row == 0) sb.AppendLine("Точной строки или ячейки в отчёте нет: указана только таблица.");
                if (where.Text.Length > 0 && where.Text != problem.Problem)
                {
                    sb.AppendLine("Что отсутствует: " + where.Text);
                }
            }
            return sb.ToString();
        }

        private void OnOpen(object sender, EventArgs e)
        {
            try
            {
                Process.Start(_path);
                _status.Text = "Исходный отчёт открыт. Программа его не изменяет.";
            }
            catch (Exception ex)
            {
                _status.Text = "Не удалось открыть файл: " + ex.Message;
            }
        }

        private void OnFindInWord(object sender, EventArgs e)
        {
            Cursor = Cursors.WaitCursor;
            try
            {
                WordLookup found = WordLocator.Find(_path, _where);
                _status.Text = found.Message;
                _status.ForeColor = found.Page > 0 ? Color.DarkGreen : Color.DarkRed;
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }
    }
}
