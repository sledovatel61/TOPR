using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;
using System.Windows.Forms;
using Topr.Core;

namespace Topr.App
{
    /// <summary>
    /// Explicit manual resolution of rows that the reader could not recognise by label.
    /// Nothing is guessed: the operator chooses the canonical table row for each quarantined row.
    /// </summary>
    public sealed class ResolveForm : Form
    {
        private readonly ZoneSlot _slot;
        private readonly List<string> _keys = new List<string>();
        private readonly List<RowModel> _canonical = new List<RowModel>();
        private readonly Dictionary<string, string> _bindings = new Dictionary<string, string>();

        private ListBox _unmatched;
        private ComboBox _combo;
        private Button _bind;
        private Label _state;
        private readonly string _fileName;

        public Dictionary<string, string> Bindings
        {
            get { return _bindings; }
        }

        public ResolveForm(ZoneSlot slot, TemplateModel model)
        {
            _slot = slot;
            _fileName = slot == null ? "отчёт" : slot.FileName;

            SuspendLayout();

            Text = "Разрешение строк — " + _fileName;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(1000, 560);
            MinimumSize = new Size(760, 420);
            AutoScaleMode = AutoScaleMode.Font;
            Font = new Font("Segoe UI", 9F);

            Label header = new Label();
            header.Dock = DockStyle.Top;
            header.Height = 56;
            header.Text =
                "Строки ниже не сопоставлены по подписи и находятся в карантине: их числа в свод НЕ попадают." +
                Environment.NewLine +
                "Выберите строку отчёта слева и каноническую строку шаблона справа, затем нажмите «Привязать»." ;

            Panel left = new Panel();
            left.Dock = DockStyle.Left;
            left.Width = 440;
            left.Padding = new Padding(6);

            Label leftTitle = new Label();
            leftTitle.Dock = DockStyle.Top;
            leftTitle.Height = 22;
            leftTitle.Text = "Строки отчёта (карантин):";

            _unmatched = new ListBox();
            _unmatched.Dock = DockStyle.Fill;

            left.Controls.Add(_unmatched);
            left.Controls.Add(leftTitle);

            Panel right = new Panel();
            right.Dock = DockStyle.Fill;
            right.Padding = new Padding(6);

            Label rightTitle = new Label();
            rightTitle.Dock = DockStyle.Top;
            rightTitle.Height = 22;
            rightTitle.Text = "Строка шаблона (каноническая):";

            Panel comboRow = new Panel();
            comboRow.Dock = DockStyle.Top;
            comboRow.Height = 34;

            _combo = new ComboBox();
            _combo.DropDownStyle = ComboBoxStyle.DropDownList;
            _combo.SetBounds(0, 4, 430, 24);
            _combo.Anchor = AnchorStyles.Left | AnchorStyles.Top | AnchorStyles.Right;

            _bind = new Button();
            _bind.Text = "Привязать";
            _bind.SetBounds(440, 4, 110, 26);
            _bind.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _bind.Click += delegate { Bind(); };

            comboRow.Controls.Add(_combo);
            comboRow.Controls.Add(_bind);

            _state = new Label();
            _state.Dock = DockStyle.Bottom;
            _state.Height = 90;
            _state.ForeColor = Color.DimGray;
            _state.Text = string.Empty;

            right.Controls.Add(_state);
            right.Controls.Add(comboRow);
            right.Controls.Add(rightTitle);

            Panel bottom = new Panel();
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 44;

            Button done = new Button();
            done.Text = "Готово";
            done.SetBounds(880, 8, 110, 28);
            done.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            done.DialogResult = DialogResult.OK;

            Button cancel = new Button();
            cancel.Text = "Отмена";
            cancel.SetBounds(760, 8, 110, 28);
            cancel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            cancel.DialogResult = DialogResult.Cancel;

            bottom.Controls.Add(done);
            bottom.Controls.Add(cancel);

            Controls.Add(right);
            Controls.Add(left);
            Controls.Add(bottom);
            Controls.Add(header);

            AcceptButton = done;
            CancelButton = cancel;

            LoadCanonical(model);
            LoadUnmatched();

            ResumeLayout(true);
        }

        private void LoadCanonical(TemplateModel model)
        {
            if (model == null) return;

            for (int t = 0; t < model.Tables.Count; t++)
            {
                TableModel table = model.Tables[t];
                if (table.Role == TableRole.Service || table.Role == TableRole.Themes) continue;

                for (int r = 0; r < table.Rows.Count; r++)
                {
                    RowModel row = table.Rows[r];
                    _canonical.Add(row);
                    string text = table.TableKey + " · " +
                                  (row.Block.Length == 0 ? "—" : row.Block) + " · " +
                                  (row.DisplayPath.Length == 0 ? row.Key : row.DisplayPath);
                    _combo.Items.Add(text);
                }
            }

            if (_combo.Items.Count > 0) _combo.SelectedIndex = 0;
        }

        private void LoadUnmatched()
        {
            _unmatched.Items.Clear();
            _keys.Clear();

            if (_slot == null || _slot.Reading == null) return;

            foreach (KeyValuePair<string, string> pair in _slot.Reading.UnmatchedRows)
            {
                _keys.Add(pair.Key);
                _unmatched.Items.Add(pair.Value.Length == 0 ? pair.Key : pair.Value);
            }

            if (_unmatched.Items.Count > 0) _unmatched.SelectedIndex = 0;
            UpdateState();
        }

        private void Bind()
        {
            int index = _unmatched.SelectedIndex;
            int comboIndex = _combo.SelectedIndex;

            if (index < 0 || index >= _keys.Count || comboIndex < 0 || comboIndex >= _canonical.Count)
            {
                System.Media.SystemSounds.Beep.Play();
                return;
            }

            if (_bindings.ContainsKey(_keys[index]))
            {
                System.Media.SystemSounds.Beep.Play();
                return;
            }

            _bindings[_keys[index]] = _canonical[comboIndex].Key;

            _unmatched.Items.RemoveAt(index);
            _keys.RemoveAt(index);

            if (_unmatched.Items.Count > 0)
            {
                _unmatched.SelectedIndex = Math.Min(index, _unmatched.Items.Count - 1);
            }

            UpdateState();
        }

        private void UpdateState()
        {
            _state.Text = "Привязано: " + _bindings.Count + "; осталось: " + _keys.Count + "." +
                          Environment.NewLine +
                          "После «Готово» отчёт будет прочитан заново с учётом привязок: числа привязанных строк " +
                          "войдут в свод, остальные останутся в карантине.";

            _bind.Enabled = _keys.Count > 0;
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (_keys.Count == 0)
            {
                _state.Text = "Неопознанных строк нет." + Environment.NewLine +
                              "Закройте окно: отчёт уже прочитан полностью.";
            }
        }
    }
}
