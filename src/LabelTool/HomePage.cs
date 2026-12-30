using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class HomePage : ManagerPageBase
    {
        private Label _statCustomers;
        private Label _statSchemes;
        private Label _statFavorites;
        private Label _statAbnormal;
        private TextBox _txtSearch;
        private DataGridView _grid;
        private readonly List<CustomerRecord> _rows = new List<CustomerRecord>();

        public HomePage(ManagerShellForm host) : base(host)
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 3;
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 62F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 104F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            this.Controls.Add(root);
            root.Controls.Add(BuildHeader(), 0, 0);
            root.Controls.Add(BuildStats(), 0, 1);
            root.Controls.Add(BuildCustomerArea(), 0, 2);
        }

        private Panel BuildHeader()
        {
            Panel p = new Panel();
            p.Dock = DockStyle.Fill;
            p.Height = 62;
            p.BackColor = ManagerTheme.PageBackground;
            Label title = ManagerTheme.MakeLabel("工作台", ManagerTheme.FontTitle, ManagerTheme.TextPrimary);
            title.Location = new Point(2, 2);
            p.Controls.Add(title);
            Label sub = ManagerTheme.MakeLabel("选择客户，进入该客户的标签模板卡片页。常用标签可直接从左侧进入。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            sub.Location = new Point(4, 40);
            p.Controls.Add(sub);
            return p;
        }

        private Panel BuildStats()
        {
            FlowLayoutPanel flow = new FlowLayoutPanel();
            flow.Dock = DockStyle.Fill;
            flow.Height = 104;
            flow.FlowDirection = FlowDirection.LeftToRight;
            flow.WrapContents = false;
            flow.BackColor = ManagerTheme.PageBackground;
            _statCustomers = AddStat(flow, "客户总数", ManagerTheme.Primary);
            _statSchemes = AddStat(flow, "标签方案", ManagerTheme.Accent);
            _statFavorites = AddStat(flow, "常用标签", ManagerTheme.Success);
            _statAbnormal = AddStat(flow, "配置异常", ManagerTheme.Warning);
            return flow;
        }

        private Label AddStat(FlowLayoutPanel flow, string title, Color color)
        {
            RoundedPanel card = new RoundedPanel();
            card.Size = new Size(228, 88);
            card.Margin = new Padding(0, 0, 14, 0);
            Label l = new Label();
            l.Text = title;
            l.ForeColor = ManagerTheme.TextMuted;
            l.Font = ManagerTheme.FontSmall;
            l.AutoSize = true;
            l.BackColor = Color.Transparent;
            l.Location = new Point(16, 12);
            card.Controls.Add(l);
            Label value = new Label();
            value.Text = "0";
            value.ForeColor = color;
            value.Font = ManagerTheme.FontHero;
            value.AutoSize = true;
            value.BackColor = Color.Transparent;
            value.Location = new Point(14, 30);
            card.Controls.Add(value);
            flow.Controls.Add(card);
            return value;
        }

        private Panel BuildCustomerArea()
        {
            Panel area = new Panel();
            area.Dock = DockStyle.Fill;
            area.BackColor = ManagerTheme.PageBackground;
            area.Padding = new Padding(0, 12, 0, 0);

            RoundedPanel card = new RoundedPanel();
            card.Dock = DockStyle.Fill;
            card.Padding = new Padding(16, 12, 16, 12);
            area.Controls.Add(card);

            Panel bar = new Panel();
            bar.Dock = DockStyle.Top;
            bar.Height = 48;
            bar.BackColor = ManagerTheme.Surface;
            Label title = ManagerTheme.MakeLabel("选择客户", ManagerTheme.FontSection, ManagerTheme.TextPrimary);
            title.Location = new Point(2, 8);
            bar.Controls.Add(title);
            Label hint = ManagerTheme.MakeLabel("搜索客户编码或名称，双击客户行进入模板卡片页。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            hint.Location = new Point(102, 13);
            bar.Controls.Add(hint);
            Label ls = ManagerTheme.MakeLabel("搜索", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            ls.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            bar.Controls.Add(ls);
            _txtSearch = new TextBox();
            _txtSearch.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _txtSearch.Size = new Size(250, 25);
            _txtSearch.Location = new Point(bar.Width - 260, 8);
            _txtSearch.TextChanged += delegate { RefreshPage(); };
            bar.Controls.Add(_txtSearch);
            Button btn = ManagerTheme.MakeButton("进入模板选择 →", true);
            btn.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btn.Size = new Size(136, 30);
            btn.Location = new Point(bar.Width - 450, 6);
            btn.Click += delegate { OpenSelected(); };
            bar.Controls.Add(btn);
            bar.Resize += delegate
            {
                _txtSearch.Location = new Point(bar.ClientSize.Width - 260, 8);
                ls.Location = new Point(bar.ClientSize.Width - 302, 13);
                btn.Location = new Point(bar.ClientSize.Width - 450, 6);
                hint.Width = Math.Max(100, bar.ClientSize.Width - 570);
            };
            hint.Width = Math.Max(100, bar.ClientSize.Width - 570);
            card.Controls.Add(bar);

            _grid = new DataGridView();
            _grid.Tag = "uiHeaders";
            _grid.Dock = DockStyle.Fill;
            ManagerTheme.StyleGrid(_grid);
            _grid.CellDoubleClick += delegate(object s, DataGridViewCellEventArgs e) { if (e.RowIndex >= 0) OpenSelected(); };
            _grid.CellFormatting += new DataGridViewCellFormattingEventHandler(OnGridFormatting);
            DataGridViewTextBoxColumn c1 = new DataGridViewTextBoxColumn(); c1.HeaderText = "客户编码"; c1.Name = "code"; c1.Width = 120;
            DataGridViewTextBoxColumn c2 = new DataGridViewTextBoxColumn(); c2.HeaderText = "客户名称"; c2.Name = "name"; c2.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            DataGridViewTextBoxColumn c3 = new DataGridViewTextBoxColumn(); c3.HeaderText = "启用模板"; c3.Name = "count"; c3.Width = 100;
            DataGridViewTextBoxColumn c4 = new DataGridViewTextBoxColumn(); c4.HeaderText = "配置状态"; c4.Name = "status"; c4.Width = 110;
            DataGridViewTextBoxColumn c5 = new DataGridViewTextBoxColumn(); c5.HeaderText = "最近使用"; c5.Name = "last"; c5.Width = 160;
            DataGridViewTextBoxColumn c6 = new DataGridViewTextBoxColumn(); c6.HeaderText = "备注"; c6.Name = "notes"; c6.Width = 220;
            _grid.Columns.AddRange(new DataGridViewColumn[] { c1, c2, c3, c4, c5, c6 });
            _grid.RowTemplate.Height = 38;
            _grid.RowHeadersVisible = false;
            _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _grid.MultiSelect = false;
            card.Controls.Add(_grid);
            _grid.BringToFront();
            return area;
        }

        private void OnGridFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _rows.Count) return;
            if (_grid.Columns[e.ColumnIndex].Name == "status")
            {
                string text = Convert.ToString(e.Value);
                if (text == "正常") e.CellStyle.ForeColor = ManagerTheme.Success;
                else if (text == "异常") e.CellStyle.ForeColor = ManagerTheme.Warning;
                else if (text == "停用") e.CellStyle.ForeColor = ManagerTheme.TextMuted;
                else e.CellStyle.ForeColor = ManagerTheme.TextMuted;
            }
        }

        private void OpenSelected()
        {
            if (_grid.CurrentRow == null) return;
            int idx = _grid.CurrentRow.Index;
            if (idx < 0 || idx >= _rows.Count) return;
            Host.OpenCustomer(_rows[idx]);
        }

        private static string CustomerStatus(CustomerRecord c, List<SchemeRecord> schemes)
        {
            if (c == null) return "";
            if (!c.Enabled) return "停用";
            if (schemes.Count == 0) return "未配置";
            bool any = false;
            foreach (SchemeRecord s in schemes)
            {
                if (!s.Enabled) continue;
                any = true;
                if (!ManagerStore.IsNormalStatus(s.LastStatus)) return "异常";
            }
            return any ? "正常" : "停用";
        }

        public override void RefreshPage()
        {
            if (_grid == null) return;
            if (ManagerStore.Data == null) ManagerStore.Initialize();
            _statCustomers.Text = ManagerStore.Data.Customers.Count.ToString();
            _statSchemes.Text = ManagerStore.Data.CountEnabledSchemes().ToString();
            _statFavorites.Text = ManagerStore.Data.CountFavorites().ToString();
            _statAbnormal.Text = ManagerStore.Data.CountAbnormalCustomers().ToString();
            _statAbnormal.ForeColor = ManagerStore.Data.CountAbnormalCustomers() > 0 ? ManagerTheme.Warning : ManagerTheme.TextMuted;

            string keyword = (_txtSearch.Text ?? "").Trim();
            _rows.Clear();
            _grid.Rows.Clear();
            List<CustomerRecord> sorted = new List<CustomerRecord>(ManagerStore.Data.Customers);
            sorted.Sort(delegate(CustomerRecord a, CustomerRecord b)
            {
                int c = a.SortOrder.CompareTo(b.SortOrder);
                if (c != 0) return c;
                return string.Compare(a.Code, b.Code, StringComparison.OrdinalIgnoreCase);
            });
            foreach (CustomerRecord c in sorted)
            {
                if (keyword.Length > 0 &&
                    (c.Code ?? "").IndexOf(keyword, StringComparison.OrdinalIgnoreCase) < 0 &&
                    (c.Name ?? "").IndexOf(keyword, StringComparison.OrdinalIgnoreCase) < 0) continue;
                List<SchemeRecord> ss = ManagerStore.Data.SchemesFor(c.Id);
                int enabled = 0;
                DateTime last = DateTime.MinValue;
                foreach (SchemeRecord s in ss)
                {
                    if (s.Enabled) enabled++;
                    if (s.LastUsedAt > last) last = s.LastUsedAt;
                }
                _rows.Add(c);
                _grid.Rows.Add(c.Code, c.Name, enabled + " 个", ManagerStore.GetCustomerStatus(c, ss), ManagerTheme.FormatRelativeTime(last), c.Notes ?? "");
            }
        }
    }
}
