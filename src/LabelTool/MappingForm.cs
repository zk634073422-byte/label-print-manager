using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class MappingForm : Form
    {
        private readonly List<string> _fields;
        private readonly string[] _columns;
        private readonly List<ComboBox> _combos = new List<ComboBox>();
        private readonly Label _hint;
        private readonly Button _auto;
        private readonly Button _ok;
        private readonly Button _cancel;

        public Dictionary<string, string> Mapping { get; private set; }

        public MappingForm(List<string> templateFields, string[] dataColumns, Dictionary<string, string> currentMapping,
                           ICollection<string> unusedFields = null)
        {
            _fields = templateFields ?? new List<string>();
            _columns = dataColumns ?? new string[0];
            Mapping = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            this.Text = "字段映射";
            this.StartPosition = FormStartPosition.CenterParent;
            this.ClientSize = new Size(600, 560);
            this.MinimumSize = new Size(520, 360);
            this.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            this.AutoScaleMode = AutoScaleMode.None;
            this.ShowInTaskbar = false;
            try { this.Icon = AppIcon.Get(); } catch { }

            Label header = new Label();
            header.Text = "模板字段 → 数据列（选「不设置」则保留模板默认值）。标注「模板未使用」的字段不会阻止打印。";
            header.AutoSize = true;
            header.ForeColor = Color.FromArgb(70, 70, 70);
            header.Location = new Point(16, 12);
            this.Controls.Add(header);

            Panel scroll = new Panel();
            scroll.Location = new Point(16, 42);
            scroll.Size = new Size(568, 450);
            scroll.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            scroll.AutoScroll = true;
            scroll.BorderStyle = BorderStyle.FixedSingle;
            scroll.BackColor = Color.White;
            this.Controls.Add(scroll);

            TableLayoutPanel table = new TableLayoutPanel();
            table.AutoSize = true;
            table.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            table.ColumnCount = 2;
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 220F));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 310F));
            table.Location = new Point(0, 0);
            table.GrowStyle = TableLayoutPanelGrowStyle.AddRows;
            scroll.Controls.Add(table);

            for (int i = 0; i < _fields.Count; i++)
            {
                string field = _fields[i];
                bool unused = unusedFields != null && unusedFields.Contains(field);
                Label l = new Label();
                l.Text = unused ? DisplayFieldName(field) + "（模板未使用）" : DisplayFieldName(field);
                l.AutoSize = true;
                if (unused) l.ForeColor = Color.FromArgb(135, 140, 145);
                l.Margin = new Padding(8, 8, 6, 4);
                table.Controls.Add(l, 0, i);

                ComboBox cb = new ComboBox();
                cb.DropDownStyle = ComboBoxStyle.DropDownList;
                cb.Width = 286;
                cb.Margin = new Padding(4, 4, 4, 4);
                cb.Items.Add(Localization.Translate("(不设置)"));
                foreach (string col in _columns) cb.Items.Add(col);
                string mapped;
                if (currentMapping != null && currentMapping.TryGetValue(field, out mapped) && mapped != null)
                {
                    int idx = Array.FindIndex(_columns, delegate(string c) { return string.Equals(c, mapped, StringComparison.OrdinalIgnoreCase); });
                    cb.SelectedIndex = idx >= 0 ? idx + 1 : 0;
                }
                else
                {
                    cb.SelectedIndex = 0;
                }
                _combos.Add(cb);
                table.Controls.Add(cb, 1, i);
            }

            if (_fields.Count == 0)
            {
                Label none = new Label();
                none.Text = "还没有可映射的模板字段。请先选择标签模板。";
                none.AutoSize = true;
                none.ForeColor = Color.FromArgb(120, 120, 120);
                none.Location = new Point(18, 58);
                this.Controls.Add(none);
                none.BringToFront();
            }

            _auto = new Button();
            _auto.Text = "按名称自动匹配";
            _auto.Location = new Point(16, 508);
            _auto.Size = new Size(132, 34);
            _auto.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            _auto.Click += new EventHandler(_auto_Click);
            this.Controls.Add(_auto);
            _auto.Enabled = _fields.Count > 0 && _columns.Length > 0;

            _ok = new Button();
            _ok.Text = "确定";
            _ok.Location = new Point(394, 508);
            _ok.Size = new Size(88, 34);
            _ok.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _ok.Click += new EventHandler(_ok_Click);
            this.Controls.Add(_ok);
            _ok.DialogResult = DialogResult.OK;

            _cancel = new Button();
            _cancel.Text = "取消";
            _cancel.Location = new Point(490, 508);
            _cancel.Size = new Size(88, 34);
            _cancel.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            _cancel.DialogResult = DialogResult.Cancel;
            this.Controls.Add(_cancel);

            this.AcceptButton = _ok;
            this.CancelButton = _cancel;

            _hint = new Label();
            _hint.AutoSize = false;
            _hint.Location = new Point(164, 512);
            _hint.Size = new Size(220, 22);
            _hint.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            _hint.ForeColor = Color.FromArgb(140, 140, 140);
            int unusedCount = 0;
            if (unusedFields != null)
            {
                for (int i = 0; i < _fields.Count; i++)
                {
                    if (unusedFields.Contains(_fields[i])) unusedCount++;
                }
            }
            _hint.Text = _fields.Count > 0
                ? ("共 " + _fields.Count + " 个模板字段" + (unusedCount > 0 ? "，其中 " + unusedCount + " 个模板未使用" : ""))
                : "";
            this.Controls.Add(_hint);
        }

        private void _auto_Click(object sender, EventArgs e)
        {
            for (int i = 0; i < _fields.Count; i++)
            {
                string field = _fields[i];
                int idx = Array.FindIndex(_columns, delegate(string c) { return string.Equals(c, field, StringComparison.OrdinalIgnoreCase); });
                _combos[i].SelectedIndex = idx >= 0 ? idx + 1 : 0;
            }
        }

        private void _ok_Click(object sender, EventArgs e)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < _fields.Count; i++)
            {
                int si = _combos[i].SelectedIndex;
                if (si > 0 && si - 1 < _columns.Length)
                {
                    map[_fields[i]] = _columns[si - 1];
                }
            }
            Mapping = map;
            this.DialogResult = DialogResult.OK;
            this.Close();
        }

        private static string DisplayFieldName(string field)
        {
            if (field == null) return "";
            return field.Replace("\r\n", " / ").Replace("\r", " / ").Replace("\n", " / ");
        }
    }
}
