using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace LabelTool
{
    public class LogsPage : ManagerPageBase
    {
        private TextBox _txtSearch;
        private ComboBox _cmbResult;
        private ComboBox _cmbPeriod;
        private DataGridView _grid;
        private Label _lblCount;
        private List<PrintLogEntry> _all = new List<PrintLogEntry>();
        private readonly List<SchemeRecord> _shownSchemes = new List<SchemeRecord>();

        public LogsPage(ManagerShellForm host) : base(host)
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 3;
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 64F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            this.Controls.Add(root);

            Panel header = new Panel();
            header.Dock = DockStyle.Fill;
            header.BackColor = ManagerTheme.PageBackground;
            Label title = ManagerTheme.MakeLabel("打印日志", ManagerTheme.FontTitle, ManagerTheme.TextPrimary);
            title.Location = new Point(2, 2);
            header.Controls.Add(title);
            Label sub = ManagerTheme.MakeLabel("记录客户、模板、Excel、打印机、勾选行、实际份数、结果和失败原因。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            sub.Location = new Point(4, 40);
            header.Controls.Add(sub);
            Button refresh = ManagerTheme.MakeButton("刷新日志", true);
            refresh.Size = new Size(108, 32);
            refresh.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            refresh.Location = new Point(header.Width - 108, 4);
            refresh.Click += delegate { RefreshPage(); Host.SetOperation("已刷新打印日志。"); };
            header.Controls.Add(refresh);
            Button export = ManagerTheme.MakeButton("导出CSV", false);
            export.Size = new Size(96, 32);
            export.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            header.Controls.Add(export);
            export.Click += delegate { ExportCsv(); };
            header.Resize += delegate
            {
                refresh.Location = new Point(Math.Max(4, header.ClientSize.Width - 108), 4);
                export.Location = new Point(Math.Max(4, refresh.Left - 104), 4);
            };
            root.Controls.Add(header, 0, 0);

            Panel toolbar = new Panel();
            toolbar.Dock = DockStyle.Fill;
            toolbar.BackColor = ManagerTheme.PageBackground;
            Label ls = ManagerTheme.MakeLabel("搜索日志", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            ls.Location = new Point(2, 11);
            toolbar.Controls.Add(ls);
            _txtSearch = new TextBox();
            _txtSearch.Location = new Point(72, 7);
            _txtSearch.Size = new Size(360, 25);
            _txtSearch.TextChanged += delegate { FillGrid(); };
            toolbar.Controls.Add(_txtSearch);
            Label lr = ManagerTheme.MakeLabel("结果", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            lr.Location = new Point(444, 11);
            toolbar.Controls.Add(lr);
            _cmbResult = new ComboBox();
            _cmbResult.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbResult.Location = new Point(480, 7);
            _cmbResult.Size = new Size(120, 25);
            _cmbResult.Items.AddRange(new object[] {
                Localization.Translate("全部结果"), Localization.Translate("成功"), Localization.Translate("失败"),
                Localization.Translate("试打-成功"), Localization.Translate("试打-失败"),
                Localization.Translate("校验未通过"), Localization.Translate("已中断") });
            _cmbResult.SelectedIndex = 0;
            _cmbResult.SelectedIndexChanged += delegate { FillGrid(); };
            toolbar.Controls.Add(_cmbResult);
            Label lp = ManagerTheme.MakeLabel("时间", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            lp.Location = new Point(612, 11);
            toolbar.Controls.Add(lp);
            _cmbPeriod = new ComboBox();
            _cmbPeriod.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbPeriod.Location = new Point(648, 7);
            _cmbPeriod.Size = new Size(122, 25);
            _cmbPeriod.Items.AddRange(new object[] {
                Localization.Translate("全部时间"), Localization.Translate("今天"),
                Localization.Translate("最近7天"), Localization.Translate("最近30天") });
            _cmbPeriod.SelectedIndex = 0;
            _cmbPeriod.SelectedIndexChanged += delegate { FillGrid(); };
            toolbar.Controls.Add(_cmbPeriod);
            _lblCount = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblCount.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            toolbar.Controls.Add(_lblCount);
            toolbar.Resize += delegate { _lblCount.Location = new Point(Math.Max(790, toolbar.ClientSize.Width - 220), 11); };
            root.Controls.Add(toolbar, 0, 1);

            _grid = new DataGridView();
            _grid.Tag = "uiHeaders";
            _grid.Dock = DockStyle.Fill;
            ManagerTheme.StyleGrid(_grid);
            _grid.ReadOnly = true;
            _grid.RowTemplate.Height = 32;
            _grid.AllowUserToResizeColumns = true;
            DataGridViewTextBoxColumn c1 = new DataGridViewTextBoxColumn(); c1.HeaderText = "时间"; c1.Name = "time"; c1.Width = 142;
            DataGridViewTextBoxColumn c2 = new DataGridViewTextBoxColumn(); c2.HeaderText = "客户"; c2.Name = "customer"; c2.Width = 120;
            DataGridViewTextBoxColumn c3 = new DataGridViewTextBoxColumn(); c3.HeaderText = "模板方案"; c3.Name = "scheme"; c3.Width = 170;
            DataGridViewTextBoxColumn c4 = new DataGridViewTextBoxColumn(); c4.HeaderText = "模板"; c4.Name = "template"; c4.Width = 170;
            DataGridViewTextBoxColumn c5 = new DataGridViewTextBoxColumn(); c5.HeaderText = "操作员"; c5.Name = "operator"; c5.Width = 74;
            DataGridViewTextBoxColumn c6 = new DataGridViewTextBoxColumn(); c6.HeaderText = "结果"; c6.Name = "result"; c6.Width = 92;
            DataGridViewTextBoxColumn c7 = new DataGridViewTextBoxColumn(); c7.HeaderText = "成功张数"; c7.Name = "copies"; c7.Width = 80;
            DataGridViewTextBoxColumn c8 = new DataGridViewTextBoxColumn(); c8.HeaderText = "打印机"; c8.Name = "printer"; c8.Width = 140;
            DataGridViewTextBoxColumn c9 = new DataGridViewTextBoxColumn(); c9.HeaderText = "勾选行 / 实际份数"; c9.Name = "rows"; c9.Width = 190;
            DataGridViewTextBoxColumn c10 = new DataGridViewTextBoxColumn(); c10.HeaderText = "Excel"; c10.Name = "excel"; c10.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            DataGridViewTextBoxColumn c11 = new DataGridViewTextBoxColumn(); c11.HeaderText = "失败原因"; c11.Name = "error"; c11.Width = 240;
            _grid.Columns.AddRange(new DataGridViewColumn[] { c1, c2, c3, c4, c5, c6, c7, c8, c9, c10, c11 });
            _grid.CellFormatting += new DataGridViewCellFormattingEventHandler(OnFormatting);
            _grid.CellDoubleClick += delegate(object s, DataGridViewCellEventArgs e)
            {
                if (e.RowIndex >= 0 && e.RowIndex < _shownSchemes.Count && _shownSchemes[e.RowIndex] != null)
                    Host.OpenWorkspace(_shownSchemes[e.RowIndex]);
            };
            root.Controls.Add(_grid, 0, 2);
        }

        private void OnFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_grid.Columns[e.ColumnIndex].Name == "result")
            {
                string r = Convert.ToString(e.Value);
                if (r == "成功" || r == "试打-成功") e.CellStyle.ForeColor = ManagerTheme.Success;
                else if (r == "失败" || r == "试打-失败" || r == "校验未通过" || r == "已中断") e.CellStyle.ForeColor = ManagerTheme.Danger;
            }
        }

        public override void RefreshPage()
        {
            _all.Clear();
            List<PrintLogEntry> logs = PrintLog.ReadAll();
            // Newest first, matching the print log CSV chronological order.
            for (int i = logs.Count - 1; i >= 0; i--) _all.Add(logs[i]);
            FillGrid();
        }

        public void FocusSearch()
        {
            if (_txtSearch == null) return;
            _txtSearch.Focus();
            _txtSearch.SelectAll();
        }

        private void FillGrid()
        {
            if (_grid == null) return;
            string kw = (_txtSearch.Text ?? "").Trim();
            _grid.Rows.Clear();
            _shownSchemes.Clear();
            int shown = 0;
            for (int i = 0; i < _all.Count; i++)
            {
                LogRowItem item = Resolve(_all[i]);
                PrintLogEntry e = _all[i];
                string hay = (item.CustomerName + " " + item.SchemeName + " " + e.Template + " " + e.Operator + " " + e.Result + " " + e.Error + " " + e.Printer).ToLowerInvariant();
                if (kw.Length > 0 && hay.IndexOf(kw.ToLowerInvariant(), StringComparison.Ordinal) < 0) continue;
            string[] resultFilters = new string[] { "", "成功", "失败", "试打-成功", "试打-失败", "校验未通过", "已中断" };
            int resultIndex = _cmbResult.SelectedIndex;
            string resultFilter = resultIndex > 0 && resultIndex < resultFilters.Length ? resultFilters[resultIndex] : "";
                if (resultFilter != "全部结果" && !string.Equals(e.Result ?? "", resultFilter, StringComparison.OrdinalIgnoreCase)) continue;
                int period = _cmbPeriod.SelectedIndex;
                if (period == 1 && e.Time.Date != DateTime.Today) continue;
                if (period == 2 && e.Time < DateTime.Today.AddDays(-6)) continue;
                if (period == 3 && e.Time < DateTime.Today.AddDays(-29)) continue;
                _grid.Rows.Add(e.Time.ToString("yyyy-MM-dd HH:mm:ss"), item.CustomerName, item.SchemeName, e.Template,
                    e.Operator, e.Result, e.CompletedCopies, e.Printer, e.SelectedRows + " / " + e.RowCopies, e.ExcelPath, e.Error);
                _shownSchemes.Add(item.Scheme);
                shown++;
            }
            _lblCount.Text = "显示 " + shown + " / " + _all.Count + " 条";
        }

        private void ExportCsv()
        {
            using (SaveFileDialog d = new SaveFileDialog())
            {
                d.Title = "导出打印日志";
                d.Filter = "CSV 文件 (*.csv)|*.csv";
                d.FileName = "打印日志_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".csv";
                if (d.ShowDialog(this) != DialogResult.OK) return;
                try
                {
                    System.Text.StringBuilder sb = new System.Text.StringBuilder();
                    for (int c = 0; c < _grid.Columns.Count; c++)
                    {
                        if (c > 0) sb.Append(',');
                        sb.Append(PrintLog.Csv(_grid.Columns[c].HeaderText));
                    }
                    sb.Append("\r\n");
                    for (int r = 0; r < _grid.Rows.Count; r++)
                    {
                        for (int c = 0; c < _grid.Columns.Count; c++)
                        {
                            if (c > 0) sb.Append(',');
                            sb.Append(PrintLog.Csv(Convert.ToString(_grid.Rows[r].Cells[c].Value)));
                        }
                        sb.Append("\r\n");
                    }
                    File.WriteAllText(d.FileName, sb.ToString(), new System.Text.UTF8Encoding(true));
                    _lblCount.Text = "已导出当前筛选的 " + _grid.Rows.Count + " 条记录";
                    Host.SetOperation("已导出打印日志：" + d.FileName);
                }
                catch (Exception ex)
                {
                    Localization.ShowMessageBox(this, "导出日志失败：" + ex.Message, "导出打印日志", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private class LogRowItem
        {
            public string CustomerName = "";
            public string SchemeName = "";
            public SchemeRecord Scheme;
        }

        private LogRowItem Resolve(PrintLogEntry e)
        {
            LogRowItem item = new LogRowItem();
            SchemeRecord match = null;
            foreach (SchemeRecord s in ManagerStore.Data.Schemes)
            {
                if (string.Equals(s.TemplatePath, e.TemplatePath, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(s.ExcelPath, e.ExcelPath, StringComparison.OrdinalIgnoreCase)) { match = s; break; }
            }
            if (match == null)
            {
                foreach (SchemeRecord s in ManagerStore.Data.Schemes)
                {
                    if (string.Equals(s.TemplatePath, e.TemplatePath, StringComparison.OrdinalIgnoreCase)) { match = s; break; }
                }
            }
            item.Scheme = match;
            if (!string.IsNullOrEmpty(e.Customer) || !string.IsNullOrEmpty(e.Scheme))
            {
                item.CustomerName = e.Customer ?? "";
                item.SchemeName = e.Scheme ?? "";
                if (match == null)
                {
                    foreach (SchemeRecord s in ManagerStore.Data.Schemes)
                    {
                        if (string.Equals(s.Name, e.Scheme, StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(s.CustomerId, FindCustomerIdByName(e.Customer), StringComparison.Ordinal))
                        { item.Scheme = s; break; }
                    }
                }
            }
            if (match != null)
            {
                if (string.IsNullOrEmpty(item.SchemeName)) item.SchemeName = match.Name;
                CustomerRecord c = ManagerStore.Data.FindCustomer(match.CustomerId);
                if (string.IsNullOrEmpty(item.CustomerName)) item.CustomerName = c == null ? "" : c.Name;
            }
            if (item.CustomerName.Length == 0) item.CustomerName = "未识别客户";
            if (item.SchemeName.Length == 0) item.SchemeName = Path.GetFileNameWithoutExtension(e.Template ?? "");
            return item;
        }

        private string FindCustomerIdByName(string name)
        {
            if (string.IsNullOrEmpty(name)) return "";
            foreach (CustomerRecord c in ManagerStore.Data.Customers)
                if (string.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase)) return c.Id;
            return "";
        }
    }
}
