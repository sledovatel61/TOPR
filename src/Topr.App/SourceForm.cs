using System;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using Topr.Core;

namespace Topr.App
{
    /// <summary>Shows exactly where every number of one zone came from.</summary>
    public sealed class SourceForm : Form
    {
        public SourceForm(ZoneSlot slot)
        {
            SuspendLayout();

            Text = "Источники цифр — " + (slot == null ? "нет данных" : slot.FileName);
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(1080, 680);
            MinimumSize = new Size(820, 520);
            AutoScaleMode = AutoScaleMode.Font;
            Font = new Font("Segoe UI", 9F);

            Label header = new Label();
            header.Dock = DockStyle.Top;
            header.Height = 54;
            header.Text = slot == null
                ? "Отчёт не выбран."
                : "Файл: " + slot.FilePath + Environment.NewLine +
                  "sha256: " + Hashing.Short(slot.Sha256, 16) + "   зона: " +
                  (slot.Zone.Length == 0 ? "не указана" : slot.Zone) + "   версия: " + slot.Version +
                  "   принят: " + (slot.Accepted ? "да" : "нет");

            DataGridView grid = new DataGridView();
            grid.Dock = DockStyle.Fill;
            grid.ReadOnly = true;
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.RowHeadersVisible = false;
            grid.AutoGenerateColumns = false;
            grid.BackgroundColor = SystemColors.Window;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;

            AddColumn(grid, "cTable", "Таблица", 60);
            AddColumn(grid, "cBlock", "Блок", 180);
            AddColumn(grid, "cRow", "Строка", 250);
            AddColumn(grid, "cColumn", "Колонка", 230);
            AddColumn(grid, "cValue", "Значение", 90);
            AddColumn(grid, "cState", "Состояние", 120);
            AddColumn(grid, "cNote", "Примечание", 300);

            TextBox details = new TextBox();
            details.Dock = DockStyle.Bottom;
            details.Height = 150;
            details.Multiline = true;
            details.ReadOnly = true;
            details.ScrollBars = ScrollBars.Vertical;
            details.BackColor = SystemColors.Window;
            details.Font = new Font("Consolas", 8.5F);

            Button close = new Button();
            close.Text = "Закрыть";
            close.Dock = DockStyle.Bottom;
            close.Height = 32;
            close.Click += delegate { Close(); };

            Controls.Add(grid);
            Controls.Add(details);
            Controls.Add(close);
            Controls.Add(header);

            if (slot != null && slot.Reading != null) Fill(grid, details, slot);

            ResumeLayout(true);
        }

        private static void AddColumn(DataGridView grid, string name, string header, int width)
        {
            DataGridViewTextBoxColumn column = new DataGridViewTextBoxColumn();
            column.Name = name;
            column.HeaderText = header;
            column.Width = width;
            column.SortMode = DataGridViewColumnSortMode.NotSortable;
            grid.Columns.Add(column);
        }

        private static void Fill(DataGridView grid, TextBox details, ZoneSlot slot)
        {
            ZoneReading reading = slot.Reading;

            for (int i = 0; i < reading.Cells.Count; i++)
            {
                CellReading cell = reading.Cells[i];
                int index = grid.Rows.Add();
                DataGridViewRow row = grid.Rows[index];
                row.Cells["cTable"].Value = cell.TableKey;
                row.Cells["cBlock"].Value = string.Empty;
                row.Cells["cRow"].Value = cell.RowDisplay;
                row.Cells["cColumn"].Value = cell.ColumnDisplay;
                row.Cells["cValue"].Value = cell.Raw.Length == 0 ? "(пусто)" : cell.Raw;
                row.Cells["cState"].Value = StateText(cell.State);
                row.Cells["cNote"].Value = cell.Note;

                if (!cell.Countable) row.DefaultCellStyle.ForeColor = Color.DimGray;
                else if (ReadingIssue(cell.State)) row.DefaultCellStyle.ForeColor = Color.DarkGoldenrod;
            }

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("Прочитано позиций: " + reading.Cells.Count +
                          "; изолировано: " + reading.IsolatedCount +
                          "; структура полная: " + (reading.StructureComplete ? "да" : "нет"));

            for (int i = 0; i < reading.Notes.Count; i++) sb.AppendLine("• " + reading.Notes[i]);

            if (reading.UnmatchedRows.Count > 0)
            {
                sb.AppendLine("Неопознанные строки (карантин, в свод не идут):");
                foreach (System.Collections.Generic.KeyValuePair<string, string> pair in reading.UnmatchedRows)
                {
                    sb.AppendLine("  - " + pair.Value + "  [" + pair.Key + "]");
                }
            }

            if (reading.Themes.Count > 0)
            {
                sb.AppendLine("Раздел 3.2 (темы, знак «+») — только просмотр, без автосведения:");
                for (int i = 0; i < reading.Themes.Count; i++)
                {
                    ThemeRowReading theme = reading.Themes[i];
                    StringBuilder marks = new StringBuilder();
                    for (int m = 0; m < theme.FlagValues.Count; m++)
                    {
                        if (marks.Length > 0) marks.Append(", ");
                        marks.Append(theme.FlagKeys.Count > m ? theme.FlagKeys[m] : "?");
                        marks.Append("=");
                        marks.Append(theme.FlagValues[m]);
                    }
                    sb.AppendLine("  " + theme.Title + "  (" + marks + ")");
                }
            }

            if (reading.Issues.Count > 0)
            {
                sb.AppendLine("Замечания чтения:");
                sb.AppendLine("  " + Issue.FormatAll(reading.Issues).Replace(Environment.NewLine, Environment.NewLine + "  "));
            }

            details.Text = sb.ToString();
        }

        private static bool ReadingIssue(ValueState state)
        {
            return state == ValueState.Empty || state == ValueState.InvalidText ||
                   state == ValueState.MergeMismatch || state == ValueState.MissingRow ||
                   state == ValueState.Unmapped;
        }

        private static string StateText(ValueState state)
        {
            switch (state)
            {
                case ValueState.Number: return "число";
                case ValueState.Zero: return "явный 0";
                case ValueState.Empty: return "пусто";
                case ValueState.StructuralNa: return "структурно н/п";
                case ValueState.InvalidText: return "не число";
                case ValueState.MergeMismatch: return "несовпадение объединения";
                case ValueState.MissingRow: return "нет строки";
                case ValueState.Unmapped: return "нет позиции в шаблоне";
                case ValueState.NotReadable: return "не прочитано";
                default: return state.ToString();
            }
        }
    }
}
