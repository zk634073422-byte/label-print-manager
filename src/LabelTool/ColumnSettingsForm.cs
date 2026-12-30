using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class ColumnSettingsForm : Form
    {
        private CheckedListBox _list;
        private List<string> _names;

        public ColumnSettingsForm(IList<string> names, IList<bool> visible)
        {
            _names = new List<string>();
            this.Text = "显示 / 隐藏列";
            this.ClientSize = new Size(380, 460);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            this.BackColor = Color.White;
            try { this.Icon = AppIcon.Get(); } catch { }

            Label hint = new Label();
            hint.Text = "勾选需要在数据表中显示的列；取消勾选可隐藏不常用列。\r\n隐藏列不会影响打印（只要模板字段仍能映射到它）。";
            hint.Dock = DockStyle.Top;
            hint.Height = 52;
            hint.ForeColor = Color.FromArgb(80, 88, 98);
            hint.Padding = new Padding(12, 10, 12, 4);
            this.Controls.Add(hint);

            _list = new CheckedListBox();
            _list.Dock = DockStyle.Fill;
            _list.CheckOnClick = true;
            _list.IntegralHeight = false;
            _list.BorderStyle = BorderStyle.FixedSingle;
            _list.Margin = new Padding(12);
            _list.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Regular, GraphicsUnit.Point);
            _list.Padding = new Padding(6);
            if (names != null)
            {
                for (int i = 0; i < names.Count; i++)
                {
                    _names.Add(names[i] ?? "");
                    bool v = (visible != null && i < visible.Count) ? visible[i] : true;
                    _list.Items.Add(_names[i], v);
                }
            }
            this.Controls.Add(_list);
            _list.BringToFront();

            TableLayoutPanel footer = new TableLayoutPanel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 50;
            footer.ColumnCount = 4;
            footer.RowCount = 1;
            footer.Padding = new Padding(8, 8, 10, 8);
            footer.BackColor = Color.FromArgb(246, 248, 251);
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 104F));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 88F));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 88F));
            this.Controls.Add(footer);

            Button showAll = MakeButton("全部显示");
            showAll.Dock = DockStyle.Fill;
            showAll.Margin = new Padding(0, 1, 8, 0);
            showAll.Click += delegate
            {
                for (int i = 0; i < _list.Items.Count; i++) _list.SetItemChecked(i, true);
            };
            footer.Controls.Add(showAll, 1, 0);

            Button ok = MakeButton("确定");
            ok.Dock = DockStyle.Fill;
            ok.Margin = new Padding(0, 1, 8, 0);
            ok.BackColor = Color.FromArgb(0, 112, 204);
            ok.ForeColor = Color.White;
            ok.FlatStyle = FlatStyle.Flat;
            ok.FlatAppearance.BorderSize = 0;
            ok.Click += delegate { this.DialogResult = DialogResult.OK; this.Close(); };
            footer.Controls.Add(ok, 2, 0);

            Button cancel = MakeButton("取消");
            cancel.Dock = DockStyle.Fill;
            cancel.Margin = new Padding(0, 1, 0, 0);
            cancel.Click += delegate { this.DialogResult = DialogResult.Cancel; this.Close(); };
            footer.Controls.Add(cancel, 3, 0);
            this.AcceptButton = ok;
            this.CancelButton = cancel;

            // The hint label is added before the list/footers; keep z-order sensible.
            hint.SendToBack();
        }

        public List<string> GetHiddenColumns()
        {
            List<string> hidden = new List<string>();
            for (int i = 0; i < _list.Items.Count; i++)
            {
                if (!_list.GetItemChecked(i)) hidden.Add(_names[i]);
            }
            return hidden;
        }

        private static Button MakeButton(string text)
        {
            Button b = new Button();
            b.Text = text;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderColor = Color.FromArgb(206, 214, 224);
            b.BackColor = Color.White;
            b.ForeColor = Color.FromArgb(42, 49, 59);
            b.UseVisualStyleBackColor = false;
            b.Cursor = Cursors.Hand;
            return b;
        }
    }
}
