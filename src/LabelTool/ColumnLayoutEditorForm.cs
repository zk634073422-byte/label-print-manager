using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    /// <summary>
    /// Manager-side editor for a scheme's data-column layout.  It stores the
    /// display order, widths, visibility and a contiguous frozen prefix.
    /// The print workspace still allows temporary drag/resize operations; the
    /// manager editor is for making those defaults persist with the scheme.
    /// </summary>
    public class ColumnLayoutEditorForm : Form
    {
        private class RowState
        {
            public string Name = "";
            public bool Visible = true;
            public string WidthText = "100";
            public bool Frozen;
        }

        private readonly List<string> _originalOrder = new List<string>();
        private readonly List<ColumnLayoutItem> _result = new List<ColumnLayoutItem>();
        private DataGridView _grid;
        private Button _btnUp;
        private Button _btnDown;
        private Button _btnShowAll;
        private Button _btnReset;
        private Button _btnOk;
        private Button _btnCancel;

        public ColumnLayoutEditorForm(IList<string> names, IList<ColumnLayoutItem> current)
        {
            if (names != null) foreach (string n in names) _originalOrder.Add(n ?? "");
            this.Text = "列布局设置";
            this.ClientSize = new Size(800, 590);
            this.MinimumSize = new Size(700, 480);
            this.StartPosition = FormStartPosition.CenterParent;
            this.MinimizeBox = false;
            this.MaximizeBox = false;
            this.ShowInTaskbar = false;
            this.Font = ManagerTheme.FontNormal;
            this.BackColor = Color.White;
            try { this.Icon = AppIcon.Get(); } catch { }
            BuildUi();
            LoadRows(current);
        }

        public List<ColumnLayoutItem> GetLayout()
        {
            List<ColumnLayoutItem> copy = new List<ColumnLayoutItem>();
            foreach (ColumnLayoutItem item in _result)
            {
                ColumnLayoutItem c = new ColumnLayoutItem();
                c.Name = item.Name; c.Width = item.Width; c.Hidden = item.Hidden; c.Frozen = item.Frozen;
                copy.Add(c);
            }
            return copy;
        }

        private void BuildUi()
        {
            Label hint = ManagerTheme.MakeLabel(
                "调整数据列的显示顺序、宽度、显示/隐藏和冻结。冻结只对从左侧开始连续勾选的可见列生效；\r\n" +
                "冻结列在打印工作区横向滚动时保持不动。此处的设置保存到方案；工作区里的临时拖动仍只在本次会话有效。",
                ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            hint.AutoSize = false;
            hint.Dock = DockStyle.Top;
            hint.Height = 52;
            hint.Padding = new Padding(16, 10, 16, 4);
            this.Controls.Add(hint);

            _grid = new DataGridView();
            _grid.Tag = "uiHeaders";
            ManagerTheme.StyleGrid(_grid);
            _grid.Dock = DockStyle.Fill;
            _grid.ReadOnly = false;
            _grid.AllowUserToAddRows = false;
            _grid.AllowUserToDeleteRows = false;
            _grid.AllowUserToResizeRows = false;
            _grid.RowHeadersVisible = false;
            _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _grid.MultiSelect = false;
            _grid.EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;
            _grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.None;
            _grid.ColumnHeadersHeight = 36;
            _grid.RowTemplate.Height = 32;

            DataGridViewTextBoxColumn order = new DataGridViewTextBoxColumn();
            order.HeaderText = "顺序"; order.Name = "order"; order.Width = 54; order.ReadOnly = true;
            order.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewCheckBoxColumn show = new DataGridViewCheckBoxColumn();
            show.HeaderText = "显示"; show.Name = "show"; show.Width = 54;
            show.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn name = new DataGridViewTextBoxColumn();
            name.HeaderText = "列名"; name.Name = "name"; name.ReadOnly = true;
            name.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            name.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewTextBoxColumn width = new DataGridViewTextBoxColumn();
            width.HeaderText = "宽度（像素）"; width.Name = "width"; width.Width = 100;
            width.SortMode = DataGridViewColumnSortMode.NotSortable;
            DataGridViewCheckBoxColumn frozen = new DataGridViewCheckBoxColumn();
            frozen.HeaderText = "冻结"; frozen.Name = "frozen"; frozen.Width = 60;
            frozen.SortMode = DataGridViewColumnSortMode.NotSortable;
            _grid.Columns.AddRange(new DataGridViewColumn[] { order, show, name, width, frozen });

            Panel gridHost = new Panel();
            gridHost.Dock = DockStyle.Fill;
            gridHost.Padding = new Padding(14, 2, 14, 2);
            gridHost.BackColor = Color.White;
            gridHost.Controls.Add(_grid);
            this.Controls.Add(gridHost);
            gridHost.BringToFront();

            Panel footer = new Panel();
            footer.Dock = DockStyle.Bottom;
            footer.Height = 58;
            footer.BackColor = Color.FromArgb(246, 248, 250);
            this.Controls.Add(footer);
            footer.BringToFront();

            FlowLayoutPanel left = new FlowLayoutPanel();
            left.Location = new Point(10, 12);
            left.Size = new Size(420, 36);
            left.WrapContents = false;
            left.BackColor = Color.Transparent;
            footer.Controls.Add(left);
            _btnUp = ManagerTheme.MakeButton("上移", false);
            _btnUp.Size = new Size(70, 30);
            _btnUp.Click += delegate { MoveSelected(-1); };
            left.Controls.Add(_btnUp);
            _btnDown = ManagerTheme.MakeButton("下移", false);
            _btnDown.Size = new Size(70, 30);
            _btnDown.Click += delegate { MoveSelected(1); };
            left.Controls.Add(_btnDown);
            _btnShowAll = ManagerTheme.MakeButton("全部显示", false);
            _btnShowAll.Size = new Size(86, 30);
            _btnShowAll.Click += delegate { SetAllVisible(); };
            left.Controls.Add(_btnShowAll);
            _btnReset = ManagerTheme.MakeButton("恢复默认", false);
            _btnReset.Size = new Size(86, 30);
            _btnReset.Click += delegate { ResetLayout(); };
            left.Controls.Add(_btnReset);

            _btnOk = ManagerTheme.MakeButton("确定", true);
            _btnOk.Size = new Size(88, 30);
            _btnOk.Click += delegate { AcceptLayout(); };
            footer.Controls.Add(_btnOk);
            _btnCancel = ManagerTheme.MakeButton("取消", false);
            _btnCancel.Size = new Size(88, 30);
            _btnCancel.DialogResult = DialogResult.Cancel;
            footer.Controls.Add(_btnCancel);
            footer.Resize += delegate
            {
                _btnCancel.Location = new Point(footer.ClientSize.Width - 100, 13);
                _btnOk.Location = new Point(_btnCancel.Left - 98, 13);
            };
            _btnCancel.Location = new Point(this.ClientSize.Width - 100, 13);
            _btnOk.Location = new Point(_btnCancel.Left - 98, 13);
            this.AcceptButton = _btnOk;
            this.CancelButton = _btnCancel;
        }

        private void LoadRows(IList<ColumnLayoutItem> current)
        {
            Dictionary<string, ColumnLayoutItem> map = new Dictionary<string, ColumnLayoutItem>(StringComparer.OrdinalIgnoreCase);
            if (current != null)
            {
                foreach (ColumnLayoutItem item in current)
                {
                    if (item == null || string.IsNullOrEmpty(item.Name) || map.ContainsKey(item.Name)) continue;
                    map[item.Name] = item;
                }
            }
            List<RowState> rows = new List<RowState>();
            HashSet<string> used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (current != null)
            {
                foreach (ColumnLayoutItem item in current)
                {
                    if (item == null || string.IsNullOrEmpty(item.Name) || !ContainsName(item.Name) || used.Contains(item.Name)) continue;
                    string exact = CanonicalName(item.Name);
                    if (exact == null) continue;
                    RowState r = new RowState();
                    r.Name = exact; r.Visible = !item.Hidden; r.Frozen = item.Frozen;
                    r.WidthText = item.Width >= 30 ? item.Width.ToString() : "100";
                    rows.Add(r);
                    used.Add(exact);
                }
            }
            foreach (string n in _originalOrder)
            {
                if (used.Contains(n)) continue;
                RowState r = new RowState();
                r.Name = n; r.Visible = true; r.WidthText = "100";
                rows.Add(r);
                used.Add(n);
            }
            Populate(rows);
        }

        private bool ContainsName(string name)
        {
            foreach (string n in _originalOrder) if (string.Equals(n, name, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private string CanonicalName(string name)
        {
            foreach (string n in _originalOrder) if (string.Equals(n, name, StringComparison.OrdinalIgnoreCase)) return n;
            return null;
        }

        private void Populate(List<RowState> rows)
        {
            _grid.Rows.Clear();
            foreach (RowState r in rows)
            {
                int i = _grid.Rows.Add((_grid.Rows.Count + 1).ToString(), r.Visible, r.Name, r.WidthText, r.Frozen);
                _grid.Rows[i].Tag = r.Frozen;
            }
        }

        private List<RowState> ReadRows()
        {
            if (_grid.IsCurrentCellInEditMode) _grid.EndEdit();
            List<RowState> rows = new List<RowState>();
            foreach (DataGridViewRow gr in _grid.Rows)
            {
                RowState r = new RowState();
                r.Name = Convert.ToString(gr.Cells["name"].Value) ?? "";
                r.Visible = gr.Cells["show"].Value is bool && (bool)gr.Cells["show"].Value;
                r.WidthText = (Convert.ToString(gr.Cells["width"].Value) ?? "").Trim();
                r.Frozen = gr.Cells["frozen"].Value is bool && (bool)gr.Cells["frozen"].Value;
                rows.Add(r);
            }
            return rows;
        }

        private void MoveSelected(int delta)
        {
            if (_grid.CurrentRow == null) return;
            int i = _grid.CurrentRow.Index;
            int j = i + delta;
            if (j < 0 || j >= _grid.Rows.Count) return;
            List<RowState> rows = ReadRows();
            RowState tmp = rows[i]; rows[i] = rows[j]; rows[j] = tmp;
            Populate(rows);
            try { _grid.CurrentCell = _grid.Rows[j].Cells["name"]; _grid.Rows[j].Selected = true; } catch { }
        }

        private void SetAllVisible()
        {
            List<RowState> rows = ReadRows();
            foreach (RowState r in rows) r.Visible = true;
            Populate(rows);
        }

        private void ResetLayout()
        {
            List<RowState> rows = new List<RowState>();
            foreach (string n in _originalOrder)
            {
                RowState r = new RowState();
                r.Name = n; r.Visible = true; r.WidthText = "100";
                rows.Add(r);
            }
            Populate(rows);
        }

        private void AcceptLayout()
        {
            List<RowState> rows = ReadRows();
            int visibleCount = 0;
            foreach (RowState r in rows)
            {
                int w;
                if (!int.TryParse(r.WidthText, out w) || w < 30 || w > 800)
                {
                    Localization.ShowMessageBox(this, "列「" + r.Name + "」的宽度必须是 30 到 800 之间的整数。", "列布局设置",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                if (r.Visible) visibleCount++;
            }
            if (visibleCount == 0)
            {
                Localization.ShowMessageBox(this, "至少保留一列显示。", "列布局设置", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            _result.Clear();
            bool allowFrozen = true;
            foreach (RowState r in rows)
            {
                int w = int.Parse(r.WidthText);
                ColumnLayoutItem it = new ColumnLayoutItem();
                it.Name = r.Name; it.Width = w; it.Hidden = !r.Visible;
                it.Frozen = false;
                if (!r.Visible)
                {
                    // Hidden columns do not break the visible frozen prefix.
                }
                else if (r.Frozen && allowFrozen)
                {
                    it.Frozen = true;
                }
                else
                {
                    allowFrozen = false;
                }
                _result.Add(it);
            }
            this.DialogResult = DialogResult.OK;
            this.Close();
        }
    }
}
