using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class ManagementPage : ManagerPageBase
    {
        private readonly bool _initialAbnormalOnly;
        private readonly List<CustomerRecord> _rows = new List<CustomerRecord>();
        private TextBox _txtSearch;
        private CheckBox _chkAbnormalOnly;
        private DataGridView _grid;
        private Panel _rightHost;
        private RoundedPanel _customerInfo;
        private Label _lblRightTitle;
        private Label _lblRightCode;
        private Label _lblRightNotes;
        private Label _lblRightStats;
        private Label _lblSummary;
        private Button _btnAddCustomer;
        private Button _btnCopyCustomer;
        private Button _btnDeleteCustomer;
        private Button _btnToggleCustomer;
        private Button _btnEditCustomer;
        private Button _btnAddScheme;
        private FlowLayoutPanel _cards;
        private CardSizeBar _cardSizeBar;
        private SchemeGroupFilter _groupFilter;
        private Button _btnRefreshThumbs;
        private int _builtCardWidth = -1;
        private int _builtCardsWidth = -1;
        private bool _handlingCardResize;
        private readonly HashSet<string> _collapsedFilterGroups = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private Label _lblNoCustomer;
        private Label _lblNoSchemes;
        private string _selectedCustomerId = "";
        private bool _loading;
        private CustomerRecord _currentCustomer;
        private bool _customerDragArmed;
        private bool _customerDragging;
        private int _customerDragRow = -1;
        private Point _customerDragStart = Point.Empty;

        public ManagementPage(ManagerShellForm host, bool abnormalOnly) : this(host, abnormalOnly, "") { }

        public ManagementPage(ManagerShellForm host, bool abnormalOnly, string preferredCustomerId) : base(host)
        {
            _initialAbnormalOnly = abnormalOnly;
            BuildUi();
            _selectedCustomerId = preferredCustomerId ?? "";
            RefreshPage();
        }

        private void BuildUi()
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 2;
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 58F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            this.Controls.Add(root);

            Panel toolbar = new Panel();
            toolbar.Dock = DockStyle.Fill;
            toolbar.BackColor = ManagerTheme.PageBackground;
            FlowLayoutPanel actions = new FlowLayoutPanel();
            actions.Dock = DockStyle.Fill;
            actions.FlowDirection = FlowDirection.LeftToRight;
            actions.WrapContents = false;
            actions.BackColor = ManagerTheme.PageBackground;
            actions.Padding = new Padding(0, 4, 0, 0);
            toolbar.Controls.Add(actions);
            _btnAddCustomer = ManagerTheme.MakeButton("＋ 新增客户", true);
            _btnAddCustomer.Size = new Size(116, 32);
            _btnAddCustomer.Click += delegate { AddCustomer(); };
            actions.Controls.Add(_btnAddCustomer);
            _btnCopyCustomer = ManagerTheme.MakeButton("复制客户", false);
            _btnCopyCustomer.Size = new Size(94, 32);
            _btnCopyCustomer.Click += delegate { CopyCustomer(); };
            actions.Controls.Add(_btnCopyCustomer);
            _btnDeleteCustomer = ManagerTheme.MakeButton("删除客户", false);
            _btnDeleteCustomer.Size = new Size(94, 32);
            _btnDeleteCustomer.ForeColor = ManagerTheme.Danger;
            _btnDeleteCustomer.Click += delegate { DeleteCustomer(); };
            actions.Controls.Add(_btnDeleteCustomer);
            _btnToggleCustomer = ManagerTheme.MakeButton("停用客户", false);
            _btnToggleCustomer.Size = new Size(94, 32);
            _btnToggleCustomer.Click += delegate { ToggleCustomer(); };
            actions.Controls.Add(_btnToggleCustomer);
            Button import = ManagerTheme.MakeButton("导入配置", false);
            import.Size = new Size(94, 32);
            import.Click += delegate { Host.Navigate("backup"); };
            actions.Controls.Add(import);
            Button export = ManagerTheme.MakeButton("导出配置", false);
            export.Size = new Size(94, 32);
            export.Click += delegate { Host.Navigate("backup"); };
            actions.Controls.Add(export);
            Button batch = ManagerTheme.MakeButton("批量设置", false);
            batch.Size = new Size(94, 32);
            batch.Click += delegate { BatchEditSchemes(); };
            actions.Controls.Add(batch);
            _lblSummary = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblSummary.AutoSize = false;
            _lblSummary.TextAlign = ContentAlignment.MiddleRight;
            _lblSummary.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            toolbar.Controls.Add(_lblSummary);
            toolbar.Resize += delegate
            {
                _lblSummary.Location = new Point(Math.Max(580, toolbar.ClientSize.Width - 360), 18);
                _lblSummary.Size = new Size(350, 22);
            };
            root.Controls.Add(toolbar, 0, 0);

            TableLayoutPanel body = new TableLayoutPanel();
            body.Dock = DockStyle.Fill;
            body.ColumnCount = 2;
            body.RowCount = 1;
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 405F));
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            body.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            body.BackColor = ManagerTheme.PageBackground;
            body.Padding = new Padding(0, 4, 0, 0);
            root.Controls.Add(body, 0, 1);

            Panel left = new Panel();
            left.Dock = DockStyle.Fill;
            left.BackColor = ManagerTheme.Surface;
            left.Padding = new Padding(0);
            left.Margin = new Padding(0, 0, 12, 0);
            left.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(ManagerTheme.Border)) e.Graphics.DrawRectangle(p, 0, 0, left.Width - 1, left.Height - 1);
            };
            body.Controls.Add(left, 0, 0);

            Panel leftTop = new Panel();
            leftTop.Dock = DockStyle.Top;
            leftTop.Height = 84;
            leftTop.BackColor = ManagerTheme.Surface;
            Label lt = ManagerTheme.MakeLabel("客户列表", ManagerTheme.FontSection, ManagerTheme.TextPrimary);
            lt.Location = new Point(14, 10);
            leftTop.Controls.Add(lt);
            Label dragHint = ManagerTheme.MakeLabel("拖动行可调整顺序", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            dragHint.Location = new Point(96, 14);
            leftTop.Controls.Add(dragHint);
            _chkAbnormalOnly = new CheckBox();
            _chkAbnormalOnly.Text = "只看异常";
            _chkAbnormalOnly.AutoSize = true;
            _chkAbnormalOnly.ForeColor = ManagerTheme.Warning;
            _chkAbnormalOnly.Location = new Point(236, 13);
            _chkAbnormalOnly.Checked = _initialAbnormalOnly;
            _chkAbnormalOnly.CheckedChanged += delegate { RefreshCustomerList(); };
            leftTop.Controls.Add(_chkAbnormalOnly);
            _txtSearch = new TextBox();
            _txtSearch.Location = new Point(14, 47);
            _txtSearch.Size = new Size(373, 25);
            _txtSearch.TextChanged += delegate { RefreshCustomerList(); };
            leftTop.Controls.Add(_txtSearch);
            Label ls = ManagerTheme.MakeLabel("搜索客户编码 / 名称", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            ls.Location = new Point(16, 27);
            leftTop.Controls.Add(ls);
            left.Controls.Add(leftTop);

            _grid = new DataGridView();
            _grid.Tag = "uiHeaders";
            _grid.Dock = DockStyle.Fill;
            ManagerTheme.StyleGrid(_grid);
            _grid.RowTemplate.Height = 36;
            _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            _grid.MultiSelect = false;
            _grid.ReadOnly = true;
            _grid.SelectionChanged += delegate { OnGridSelectionChanged(); };
            _grid.CellDoubleClick += delegate(object s, DataGridViewCellEventArgs e) { if (e.RowIndex >= 0) OpenCurrentCustomerTemplates(); };
            _grid.MouseDown += OnCustomerGridMouseDown;
            _grid.MouseMove += OnCustomerGridMouseMove;
            _grid.MouseUp += OnCustomerGridMouseUp;
            DataGridViewTextBoxColumn c1 = new DataGridViewTextBoxColumn(); c1.HeaderText = "客户编码"; c1.Name = "code"; c1.Width = 82;
            DataGridViewTextBoxColumn c2 = new DataGridViewTextBoxColumn(); c2.HeaderText = "客户名称"; c2.Name = "name"; c2.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            DataGridViewTextBoxColumn c3 = new DataGridViewTextBoxColumn(); c3.HeaderText = "模板"; c3.Name = "count"; c3.Width = 48;
            DataGridViewTextBoxColumn c4 = new DataGridViewTextBoxColumn(); c4.HeaderText = "状态"; c4.Name = "status"; c4.Width = 62;
            DataGridViewTextBoxColumn c5 = new DataGridViewTextBoxColumn(); c5.HeaderText = "最近使用"; c5.Name = "last"; c5.Width = 86;
            _grid.Columns.AddRange(new DataGridViewColumn[] { c1, c2, c3, c4, c5 });
            _grid.CellFormatting += new DataGridViewCellFormattingEventHandler(OnGridFormatting);
            left.Controls.Add(_grid);
            _grid.BringToFront();

            _rightHost = new Panel();
            _rightHost.Dock = DockStyle.Fill;
            _rightHost.BackColor = ManagerTheme.PageBackground;
            _rightHost.Margin = new Padding(0);
            body.Controls.Add(_rightHost, 1, 0);

            _customerInfo = new RoundedPanel();
            _customerInfo.Dock = DockStyle.Top;
            _customerInfo.Height = 96;
            _customerInfo.FillColor = ManagerTheme.Surface;
            _customerInfo.BorderColor = ManagerTheme.Border;
            _rightHost.Controls.Add(_customerInfo);
            Label ci = ManagerTheme.MakeLabel("客户基本信息", ManagerTheme.FontBold, ManagerTheme.TextMuted);
            ci.Location = new Point(16, 10);
            _customerInfo.Controls.Add(ci);
            _lblRightTitle = ManagerTheme.MakeLabel("请选择客户", ManagerTheme.FontTitle, ManagerTheme.TextPrimary);
            _lblRightTitle.Location = new Point(14, 29);
            _customerInfo.Controls.Add(_lblRightTitle);
            _lblRightCode = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblRightCode.Location = new Point(16, 65);
            _customerInfo.Controls.Add(_lblRightCode);
            _lblRightNotes = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblRightNotes.Location = new Point(150, 65);
            _lblRightNotes.AutoEllipsis = true;
            _lblRightNotes.AutoSize = true;
            _customerInfo.Controls.Add(_lblRightNotes);
            _lblRightStats = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblRightStats.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _customerInfo.Controls.Add(_lblRightStats);
            _btnEditCustomer = ManagerTheme.MakeButton("编辑客户信息", false);
            _btnEditCustomer.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnEditCustomer.Size = new Size(110, 30);
            _btnEditCustomer.Click += delegate { EditCustomer(); };
            _customerInfo.Controls.Add(_btnEditCustomer);
            _btnAddScheme = ManagerTheme.MakeButton("＋ 新增方案", true);
            _btnAddScheme.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnAddScheme.Size = new Size(106, 30);
            _btnAddScheme.Click += delegate { AddScheme(); };
            _customerInfo.Controls.Add(_btnAddScheme);
            _customerInfo.Resize += delegate
            {
                _btnAddScheme.Location = new Point(_customerInfo.ClientSize.Width - 122, 12);
                _btnEditCustomer.Location = new Point(_customerInfo.ClientSize.Width - 240, 12);
                _lblRightStats.Location = new Point(_customerInfo.ClientSize.Width - 360, 20);
                _lblRightStats.AutoSize = false;
                _lblRightStats.Size = new Size(106, 20);
                _lblRightStats.TextAlign = ContentAlignment.MiddleRight;
                _lblRightTitle.AutoSize = false;
                _lblRightTitle.Size = new Size(Math.Max(160, _customerInfo.ClientSize.Width - 370), 34);
                _lblRightTitle.AutoEllipsis = true;
                _lblRightNotes.MaximumSize = new Size(Math.Max(100, _customerInfo.ClientSize.Width - 170), 22);
            };

            _cards = new FlowLayoutPanel();
            _cards.Dock = DockStyle.Fill;
            _cards.AutoScroll = true;
            _cards.HorizontalScroll.Visible = false;
            _cards.Layout += delegate
            {
                if (_cards.HorizontalScroll.Visible) _cards.HorizontalScroll.Visible = false;
                CardLayoutPreferences.HideHorizontalScroll(_cards);
            };
            _cards.WrapContents = true;
            _cards.BackColor = ManagerTheme.PageBackground;
            // Leave room below the last row so the bottom buttons stay fully
            // visible above the horizontal scrollbar (and the window edge).
            _cards.Padding = new Padding(0, 34, 0, 28);
            _rightHost.Controls.Add(_cards);
            _cards.BringToFront();
            _cards.Resize += delegate { OnCardsResize(); };
            _cards.ClientSizeChanged += delegate { OnCardsResize(); };
            _cardSizeBar = new CardSizeBar("");
            _cardSizeBar.Location = new Point(0, 96);
            _cardSizeBar.Size = new Size(_rightHost.ClientSize.Width, 34);
            _cardSizeBar.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            _rightHost.Controls.Add(_cardSizeBar);
            _groupFilter = new SchemeGroupFilter();
            _groupFilter.Dock = DockStyle.Fill;
            _groupFilter.FilterChanged += delegate { if (!_loading) UpdateRightPanel(); };
            _groupFilter.ManageRequested += delegate { ManageSchemeGroups(); };
            _cardSizeBar.LeftHost.Controls.Add(_groupFilter);
            _btnRefreshThumbs = ManagerTheme.MakeButton(Localization.T("thumb.refresh_all"), false);
            _btnRefreshThumbs.Height = 26;
            _btnRefreshThumbs.Width = Math.Max(126, TextRenderer.MeasureText(_btnRefreshThumbs.Text, _btnRefreshThumbs.Font).Width + 22);
            _btnRefreshThumbs.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnRefreshThumbs.Click += delegate { RefreshAllSchemeThumbnails(); };
            _cardSizeBar.LeftHost.Controls.Add(_btnRefreshThumbs);
            _btnRefreshThumbs.BringToFront();
            _cardSizeBar.LeftHost.Resize += delegate { PositionRefreshThumbButton(); };
            PositionRefreshThumbButton();
            _cardSizeBar.LevelChanged += delegate { UpdateRightPanel(); };
            _cardSizeBar.BringToFront();
            _rightHost.Resize += delegate { _cardSizeBar.Width = _rightHost.ClientSize.Width; };

            _lblNoCustomer = new Label();
            _lblNoCustomer.Dock = DockStyle.Fill;
            _lblNoCustomer.Text = "请选择左侧客户，或新增客户。";
            _lblNoCustomer.TextAlign = ContentAlignment.MiddleCenter;
            _lblNoCustomer.ForeColor = ManagerTheme.TextMuted;
            _lblNoCustomer.BackColor = ManagerTheme.PageBackground;
            _rightHost.Controls.Add(_lblNoCustomer);
            _lblNoCustomer.BringToFront();
            _lblNoSchemes = new Label();
            _lblNoSchemes.Text = "该客户还没有标签方案。\r\n点击右上角“＋ 新增方案”设置 Excel、模板与打印规则。";
            _lblNoSchemes.TextAlign = ContentAlignment.MiddleCenter;
            _lblNoSchemes.ForeColor = ManagerTheme.TextMuted;
            _lblNoSchemes.BackColor = ManagerTheme.PageBackground;
            _lblNoSchemes.Dock = DockStyle.Fill;
            _lblNoSchemes.Visible = false;
            _rightHost.Controls.Add(_lblNoSchemes);
            _lblNoSchemes.BringToFront();
        }

        private static string CustomerStatus(CustomerRecord c, List<SchemeRecord> schemes)
        {
            if (c == null) return "";
            if (!c.Enabled) return "停用";
            if (schemes.Count == 0) return "未配置";
            bool anyEnabled = false;
            foreach (SchemeRecord s in schemes)
            {
                if (!s.Enabled) continue;
                anyEnabled = true;
                if (!ManagerStore.IsNormalStatus(s.LastStatus)) return "异常";
            }
            return anyEnabled ? "正常" : "停用";
        }

        private void OnGridFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= _rows.Count) return;
            string col = _grid.Columns[e.ColumnIndex].Name;
            if (col == "status")
            {
                string text = Convert.ToString(e.Value);
                e.CellStyle.ForeColor = text == "正常" ? ManagerTheme.Success :
                    (text == "异常" ? ManagerTheme.Warning : ManagerTheme.TextMuted);
                e.CellStyle.Font = ManagerTheme.FontBold;
            }
        }

        public override void RefreshPage()
        {
            RefreshCustomerList();
        }

        public void FocusSearch()
        {
            if (_txtSearch == null) return;
            _txtSearch.Focus();
            _txtSearch.SelectAll();
        }

        private void RefreshCustomerList()
        {
            if (_grid == null) return;
            _loading = true;
            string keep = _selectedCustomerId;
            string keyword = (_txtSearch.Text ?? "").Trim();
            _rows.Clear();
            _grid.Rows.Clear();
            List<CustomerRecord> sorted = new List<CustomerRecord>(ManagerStore.Data.Customers);
            sorted.Sort(delegate(CustomerRecord a, CustomerRecord b)
            {
                // Manually dragged order wins.  Customers that have never
                // been arranged keep the old recent-use ordering as a fallback.
                int c = a.SortOrder.CompareTo(b.SortOrder);
                if (c != 0) return c;
                DateTime la = DateTime.MinValue, lb = DateTime.MinValue;
                foreach (SchemeRecord s in ManagerStore.Data.SchemesFor(a.Id)) if (s.LastUsedAt > la) la = s.LastUsedAt;
                foreach (SchemeRecord s in ManagerStore.Data.SchemesFor(b.Id)) if (s.LastUsedAt > lb) lb = s.LastUsedAt;
                c = lb.CompareTo(la);
                if (c != 0) return c;
                c = a.SortOrder.CompareTo(b.SortOrder);
                if (c != 0) return c;
                return string.Compare(a.Code, b.Code, StringComparison.OrdinalIgnoreCase);
            });
            int idxToSelect = -1;
            foreach (CustomerRecord c in sorted)
            {
                if (keyword.Length > 0 &&
                    (c.Code ?? "").IndexOf(keyword, StringComparison.OrdinalIgnoreCase) < 0 &&
                    (c.Name ?? "").IndexOf(keyword, StringComparison.OrdinalIgnoreCase) < 0) continue;
                List<SchemeRecord> schemes = ManagerStore.Data.SchemesFor(c.Id);
                string status = ManagerStore.GetCustomerStatus(c, schemes);
                if (_chkAbnormalOnly.Checked && c.Enabled && status == "正常") continue;
                if (_chkAbnormalOnly.Checked && !c.Enabled) continue;
                _rows.Add(c);
                DateTime lastUsed = DateTime.MinValue;
                foreach (SchemeRecord sc in schemes) if (sc.LastUsedAt > lastUsed) lastUsed = sc.LastUsedAt;
                _grid.Rows.Add(c.Code, c.Name, schemes.Count.ToString(), status,
                    lastUsed == DateTime.MinValue ? "—" : lastUsed.ToString("MM-dd HH:mm"));
                if (c.Id == keep) idxToSelect = _rows.Count - 1;
            }
            if (idxToSelect < 0 && _rows.Count > 0) idxToSelect = 0;
            if (idxToSelect >= 0)
            {
                _grid.ClearSelection();
                _grid.Rows[idxToSelect].Selected = true;
                _grid.CurrentCell = _grid.Rows[idxToSelect].Cells[0];
                _selectedCustomerId = _rows[idxToSelect].Id;
            }
            else
            {
                _selectedCustomerId = "";
            }
            _loading = false;
            if (Host != null && _selectedCustomerId.Length > 0) Host.RememberCustomer(_selectedCustomerId);
            int enabledCustomers = 0;
            foreach (CustomerRecord c in ManagerStore.Data.Customers) if (c.Enabled) enabledCustomers++;
            int abnormalCustomers = ManagerStore.Data.CountAbnormalCustomers();
            _lblSummary.Text = "共 " + ManagerStore.Data.Customers.Count + " 家客户，启用 " + enabledCustomers + " 家，异常 " + abnormalCustomers + " 家";
            _lblSummary.ForeColor = abnormalCustomers > 0 ? ManagerTheme.Warning : ManagerTheme.TextMuted;
            UpdateRightPanel();
        }

        private void OnGridSelectionChanged()
        {
            if (_loading || _customerDragging) return;
            if (_grid.CurrentRow == null) { _selectedCustomerId = ""; UpdateRightPanel(); return; }
            int idx = _grid.CurrentRow.Index;
            if (idx < 0 || idx >= _rows.Count) return;
            _selectedCustomerId = _rows[idx].Id;
            if (Host != null) Host.RememberCustomer(_selectedCustomerId);
            UpdateRightPanel();
        }

        private void UpdateRightPanel()
        {
            if (_customerInfo == null) return;
            _currentCustomer = ManagerStore.Data.FindCustomer(_selectedCustomerId);
            bool has = _currentCustomer != null;
            _customerInfo.Visible = has;
            _btnEditCustomer.Enabled = has;
            _btnAddScheme.Enabled = has;
            _btnCopyCustomer.Enabled = has;
            _btnDeleteCustomer.Enabled = has;
            _btnToggleCustomer.Enabled = has;
            _lblNoCustomer.Visible = !has;
            if (!has)
            {
                _cards.Visible = false;
                _lblNoSchemes.Visible = false;
                _cardSizeBar.Visible = false;
                _btnToggleCustomer.Text = "停用客户";
                return;
            }
            _customerInfo.Visible = true;
            _lblRightTitle.Text = _currentCustomer.Name;
            _lblRightCode.Text = "客户编码  " + _currentCustomer.Code;
            _lblRightNotes.Text = string.IsNullOrEmpty(_currentCustomer.Notes) ? "" : "备注：" + _currentCustomer.Notes;
            List<SchemeRecord> schemes = ManagerStore.Data.SchemesFor(_currentCustomer.Id);
            schemes.Sort(delegate(SchemeRecord a, SchemeRecord b)
            {
                int c = a.SortOrder.CompareTo(b.SortOrder);
                if (c != 0) return c;
                return a.CreatedAt.CompareTo(b.CreatedAt);
            });
            int enabled = 0, abnormal = 0;
            foreach (SchemeRecord s in schemes)
            {
                if (s.Enabled) enabled++;
                if (s.Enabled && !ManagerStore.IsNormalStatus(s.LastStatus)) abnormal++;
            }
            _lblRightStats.Text = (enabled == 0 ? "未启用" : (abnormal > 0 ? abnormal + " 项异常" : "正常"));
            _lblRightStats.ForeColor = abnormal > 0 ? ManagerTheme.Warning : ManagerTheme.Success;
            _btnToggleCustomer.Text = _currentCustomer.Enabled ? "停用客户" : "启用客户";
            _lblRightNotes.MaximumSize = new Size(Math.Max(100, _customerInfo.ClientSize.Width - 170), 22);
            _lblRightNotes.Visible = _lblRightNotes.Text.Length > 0;

            _groupFilter.Reload(_currentCustomer);
            string groupKey = _groupFilter.SelectedValue;
            List<SchemeRecord> shown = new List<SchemeRecord>();
            if (groupKey == SchemeGrouping.AllGroups) shown.AddRange(schemes);
            else
            {
                foreach (SchemeRecord s in schemes)
                {
                    bool match = groupKey.Length == 0
                        ? SchemeGrouping.Normalize(s.Group).Length == 0
                        : SchemeGrouping.Same(s.Group, groupKey);
                    if (match) shown.Add(s);
                }
            }
            int level = CardLayoutPreferences.Level;
            int cardWidth = CardLayoutPreferences.ComputeCardWidth(CardLayoutPreferences.UsableCardsWidth(_cards), level);
            int thumbHeight = CardLayoutPreferences.ThumbnailHeightForWidth(cardWidth);
            bool compact = CardLayoutPreferences.IsCompact(cardWidth);
            _builtCardWidth = cardWidth;
            _builtCardsWidth = _cards.ClientSize.Width;
            _cards.SuspendLayout();
            _cards.Controls.Clear();
            _cards.AutoScroll = false;
            bool allowDrag = groupKey == SchemeGrouping.AllGroups;
            int namedGroupsWithCards = 0;
            List<string> groupNames = SchemeGrouping.GetGroups(_currentCustomer);
            if (allowDrag)
            {
                foreach (string g in groupNames)
                {
                    bool any = false;
                    foreach (SchemeRecord s0 in shown) if (SchemeGrouping.Same(s0.Group, g)) { any = true; break; }
                    if (any) namedGroupsWithCards++;
                }
            }
            if (allowDrag && namedGroupsWithCards > 0)
            {
                foreach (string g in groupNames)
                {
                    List<SchemeRecord> members = shown.FindAll(delegate(SchemeRecord x) { return SchemeGrouping.Same(x.Group, g); });
                    if (members.Count == 0) continue;
                    string collapseKey = "g:" + g.ToLowerInvariant();
                    bool collapsed = _collapsedFilterGroups.Contains(collapseKey);
                    Label h = CardLayoutPreferences.MakeGroupHeader((collapsed ? "▸ " : "▾ ") + g + "  ·  " + members.Count + " 个", CardLayoutPreferences.UsableCardsWidth(_cards));
                    h.Cursor = Cursors.Hand;
                    h.Click += delegate { if (!_collapsedFilterGroups.Add(collapseKey)) _collapsedFilterGroups.Remove(collapseKey); UpdateRightPanel(); };
                    _cards.Controls.Add(h);
                    if (!collapsed) foreach (SchemeRecord s in members) AddSchemeCard(s, cardWidth, thumbHeight, compact, allowDrag);
                }
                List<SchemeRecord> ungrouped = shown.FindAll(delegate(SchemeRecord x) { return SchemeGrouping.Normalize(x.Group).Length == 0; });
                if (ungrouped.Count > 0)
                {
                    string collapseKey = "g:__ungrouped__";
                    bool collapsed = _collapsedFilterGroups.Contains(collapseKey);
                    Label h = CardLayoutPreferences.MakeGroupHeader((collapsed ? "▸ " : "▾ ") + "未分组  ·  " + ungrouped.Count + " 个", CardLayoutPreferences.UsableCardsWidth(_cards));
                    h.ForeColor = ManagerTheme.TextMuted;
                    h.Cursor = Cursors.Hand;
                    h.Click += delegate { if (!_collapsedFilterGroups.Add(collapseKey)) _collapsedFilterGroups.Remove(collapseKey); UpdateRightPanel(); };
                    _cards.Controls.Add(h);
                    if (!collapsed) foreach (SchemeRecord s in ungrouped) AddSchemeCard(s, cardWidth, thumbHeight, compact, allowDrag);
                }
            }
            else
            {
                for (int i = 0; i < shown.Count; i++) AddSchemeCard(shown[i], cardWidth, thumbHeight, compact, allowDrag);
            }
            if (shown.Count == 0 && schemes.Count > 0)
            {
                // Keep the filter toolbar usable when a group has no schemes yet.
                Label emptyGroup = new Label();
                emptyGroup.AutoSize = true;
                emptyGroup.MaximumSize = new Size(Math.Max(240, _cards.ClientSize.Width - 40), 0);
                emptyGroup.ForeColor = ManagerTheme.TextMuted;
                emptyGroup.BackColor = ManagerTheme.PageBackground;
                emptyGroup.Margin = new Padding(10, 30, 10, 10);
                emptyGroup.Text = "当前分组下还没有标签方案。\r\n可以切换其他分组，或在方案编辑的“分组”中选择这个分组。";
                _cards.Controls.Add(emptyGroup);
            }
            if (_cards.Controls.Count > 0)
            {
                Panel bottomSpace = new Panel();
                bottomSpace.Height = 48;
                bottomSpace.Width = Math.Max(100, CardLayoutPreferences.UsableCardsWidth(_cards) - 40);
                bottomSpace.Margin = new Padding(8, 0, 8, 0);
                bottomSpace.BackColor = ManagerTheme.PageBackground;
                bottomSpace.TabStop = false;
                _cards.Controls.Add(bottomSpace);
            }
            _cards.ResumeLayout();
            _cards.AutoScroll = true;
            _cards.PerformLayout();
            _cards.AutoScrollPosition = new Point(0, 0);
            _cards.HorizontalScroll.Visible = false;
            CardLayoutPreferences.HideHorizontalScroll(_cards);
            _cards.Visible = shown.Count > 0 || schemes.Count > 0;
            _lblNoSchemes.Visible = schemes.Count == 0;
            _cardSizeBar.Visible = schemes.Count > 0;
            if (_lblNoSchemes.Visible) _lblNoSchemes.BringToFront();
            bool anyCard = false;
            foreach (Control c in _cards.Controls) if (c is SchemeCard) { anyCard = true; break; }
            if (_cards.Visible && shown.Count > 0 && anyCard) CardLayoutPreferences.UpdatePerRow(_cards, _cardSizeBar);
            else _cardSizeBar.SetPerRow(0);
        }

        private void AddSchemeCard(SchemeRecord s, int cardWidth, int thumbHeight, bool compact, bool allowDrag)
        {
            SchemeCard card = new SchemeCard(s, _currentCustomer, cardWidth, true, true, allowDrag, thumbHeight, compact);
            card.PrintRequested += delegate(object sender, EventArgs e) { Host.OpenWorkspace(((SchemeCard)sender).Scheme); };
            card.PreviewRequested += delegate(object sender, EventArgs e) { SchemePreviewForm.ShowPreview(this, ((SchemeCard)sender).Scheme); };
            card.EditRequested += delegate(object sender, EventArgs e) { EditScheme(((SchemeCard)sender).Scheme); };
            card.ThumbnailRefreshRequested += delegate(object sender, EventArgs e) { RefreshSchemeThumbnail(((SchemeCard)sender).Scheme); };
            card.FavoriteChanged += delegate { Host.RefreshSystemStatus(); RefreshCustomerListQuietly(); };
            card.CardSelected += delegate(object sender, EventArgs e) { SelectCard((SchemeCard)sender); };
            card.ReorderDropRequested += delegate(object sender, EventArgs e) { ReorderSchemeCard((SchemeCard)sender); };
            card.ContextMenuStrip = BuildSchemeMenu(s, card);
            _cards.Controls.Add(card);
        }

        private void OnCardsResize()
        {
            if (_handlingCardResize || _cards == null || _currentCustomer == null) return;
            _handlingCardResize = true;
            try
            {
                int usable = CardLayoutPreferences.UsableCardsWidth(_cards);
                if (usable <= 0) return;
                int width = CardLayoutPreferences.ComputeCardWidth(usable, CardLayoutPreferences.Level);
                int cardsWidth = _cards.ClientSize.Width;
                if (_builtCardWidth > 0 && (width != _builtCardWidth || cardsWidth != _builtCardsWidth))
                {
                    if (_cards.Visible) UpdateRightPanel();
                }
                else if (_cards.Visible)
                {
                    bool any = false;
                    foreach (Control c in _cards.Controls) if (c is SchemeCard && c.Visible) { any = true; break; }
                    if (any) CardLayoutPreferences.UpdatePerRow(_cards, _cardSizeBar);
                }
            }
            finally { _handlingCardResize = false; }
        }

        private void RefreshCustomerListQuietly()
        {
            // Favourite changes must not move the currently selected customer.
            _loading = true;
            foreach (Control c in _cards.Controls)
            {
                SchemeCard card = c as SchemeCard;
                if (card != null) card.Invalidate();
            }
            _loading = false;
        }

        private void SelectCard(SchemeCard selected)
        {
            if (_cards == null) return;
            foreach (Control c in _cards.Controls)
            {
                SchemeCard card = c as SchemeCard;
                if (card != null) card.SelectedCard = (card == selected);
            }
        }

        private int NextCustomerSortOrder()
        {
            int max = -1;
            foreach (CustomerRecord c in ManagerStore.Data.Customers) if (c.SortOrder > max) max = c.SortOrder;
            return max + 1;
        }

        private void OnCustomerGridMouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            // Reordering is only allowed in the complete, unfiltered list so
            // relative order of hidden rows is never guessed.
            if ((_txtSearch.Text ?? "").Trim().Length > 0 || _chkAbnormalOnly.Checked) return;
            int row = _grid.HitTest(e.X, e.Y).RowIndex;
            if (row < 0 || row >= _rows.Count) return;
            _customerDragArmed = true;
            _customerDragging = false;
            _customerDragRow = row;
            _customerDragStart = Cursor.Position;
        }

        private void OnCustomerGridMouseMove(object sender, MouseEventArgs e)
        {
            if (!_customerDragArmed || _customerDragRow < 0 || _customerDragRow >= _rows.Count) return;
            Point p = Cursor.Position;
            if (Math.Abs(p.X - _customerDragStart.X) < SystemInformation.DragSize.Width &&
                Math.Abs(p.Y - _customerDragStart.Y) < SystemInformation.DragSize.Height) return;
            _customerDragArmed = false;
            // Use the grid's normal mouse capture rather than an OLE drag loop.
            // The release handler computes the final drop position from the
            // cursor and inserts the dragged row there.
            _customerDragging = true;
            _grid.Capture = true;
            _grid.Cursor = Cursors.SizeNS;
        }

        private void OnCustomerGridMouseUp(object sender, MouseEventArgs e)
        {
            if (_customerDragging)
            {
                _customerDragging = false;
                _customerDragArmed = false;
                _grid.Cursor = Cursors.Default;
                int from = _customerDragRow;
                _customerDragRow = -1;
                if (from >= 0 && from < _rows.Count)
                {
                    CustomerRecord dragged = _rows[from];
                    Point pt = _grid.PointToClient(Cursor.Position);
                    DataGridView.HitTestInfo hit = _grid.HitTest(pt.X, pt.Y);
                    int target = hit.RowIndex;
                    if (target >= 0 && target < _rows.Count)
                    {
                        Rectangle rowRect = _grid.GetRowDisplayRectangle(target, false);
                        int insert = target;
                        if (pt.Y > rowRect.Top + rowRect.Height / 2) insert++;
                        MoveCustomerToInsert(dragged, insert);
                        return;
                    }
                }
                // Cancelled outside the rows: re-sync the right pane with the
                // row that is actually selected now.
                OnGridSelectionChanged();
                return;
            }
            _customerDragArmed = false;
            _customerDragRow = -1;
        }

        private void MoveCustomerToInsert(CustomerRecord dragged, int insert)
        {
            List<CustomerRecord> ordered = new List<CustomerRecord>(_rows);
            int from = ordered.IndexOf(dragged);
            if (from < 0) return;
            if (insert < 0) insert = 0;
            if (insert > ordered.Count) insert = ordered.Count;
            ordered.RemoveAt(from);
            if (insert > from) insert--;
            if (insert == from) return;
            ordered.Insert(insert, dragged);
            for (int i = 0; i < ordered.Count; i++) ordered[i].SortOrder = i;
            // Keep the in-memory collection in display order too; most pages
            // already sort by SortOrder, this also makes serialization tidy.
            ManagerStore.Data.Customers.Clear();
            ManagerStore.Data.Customers.AddRange(ordered);
            ManagerStore.Save();
            _selectedCustomerId = dragged.Id;
            Host.RefreshQuickCustomers();
            Host.SetOperation("已调整客户顺序：" + dragged.Name);
            RefreshCustomerList();
        }

        private void ReorderSchemeCard(SchemeCard dragged)
        {
            if (dragged == null || _cards == null || !_cards.Controls.Contains(dragged)) return;
            if (_groupFilter != null && !_groupFilter.IsAll) return;
            Point pt = _cards.PointToClient(dragged.LastDropScreenPoint);
            List<SchemeCard> cards = new List<SchemeCard>();
            SchemeCard target = null;
            foreach (Control c in _cards.Controls)
            {
                SchemeCard card = c as SchemeCard;
                if (card == null) continue;
                cards.Add(card);
                if (card.Bounds.Contains(pt)) target = card;
            }
            int from = cards.IndexOf(dragged);
            if (from < 0) return;
            int insert;
            if (target == null) insert = cards.Count;
            else
            {
                insert = cards.IndexOf(target);
                if (pt.X > target.Bounds.Left + target.Width / 2) insert++;
            }
            if (insert > from) insert--;
            if (insert < 0) insert = 0;
            if (insert > cards.Count - 1) insert = cards.Count - 1;
            if (insert == from) return;
            cards.RemoveAt(from);
            cards.Insert(insert, dragged);
            for (int i = 0; i < cards.Count; i++) cards[i].Scheme.SortOrder = i;
            ManagerStore.Save();
            _selectedCustomerId = _currentCustomer != null ? _currentCustomer.Id : dragged.Scheme.CustomerId;
            Host.SetOperation("已调整标签方案顺序：" + dragged.Scheme.Name);
            RefreshCustomerList();
        }

        private ContextMenuStrip BuildSchemeMenu(SchemeRecord s, SchemeCard card)
        {
            ContextMenuStrip m = new ContextMenuStrip();
            m.Items.Add(Localization.Translate("编辑配置"), null, delegate { EditScheme(s); });
            m.Items.Add(Localization.Translate("设置客户分组…"), null, delegate { AssignSchemeGroup(s); });
            m.Items.Add(Localization.Translate("刷新缩略图"), null, delegate { RefreshSchemeThumbnail(s); });
            m.Items.Add(Localization.Translate("复制方案"), null, delegate { CopyScheme(s); });
            ToolStripItem defaultItem = m.Items.Add(Localization.Translate("设为默认方案"), null, delegate { SetDefaultScheme(s); });
            m.Items.Add(Localization.Translate("删除方案"), null, delegate { DeleteScheme(s); });
            m.Opening += delegate
            {
                defaultItem.Enabled = !s.IsDefault;
            };
            return m;
        }

        private void AssignSchemeGroup(SchemeRecord s)
        {
            if (s == null || _currentCustomer == null) return;
            using (SchemeGroupPickerForm f = new SchemeGroupPickerForm(_currentCustomer, s))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                s.Group = SchemeGrouping.Register(_currentCustomer, f.SelectedGroup);
                try { ManagerStore.Save(); }
                catch (Exception ex)
                {
                    Localization.ShowMessageBox(this, "保存客户分组失败：" + ex.Message, "方案分组", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            _groupFilter.Reload(_currentCustomer);
            RefreshCustomerList();
        }

        private void ManageSchemeGroups()
        {
            if (_currentCustomer == null) return;
            using (SchemeGroupManagerForm f = new SchemeGroupManagerForm(_currentCustomer))
            {
                f.ShowDialog(this);
            }
            _groupFilter.Reload(_currentCustomer);
            RefreshCustomerList();
        }

        private void BatchEditSchemes()
        {
            if (_currentCustomer == null) return;
            List<SchemeRecord> all = ManagerStore.Data.SchemesFor(_currentCustomer.Id);
            if (all.Count == 0)
            {
                Localization.ShowMessageBox(this, "当前客户还没有可设置的标签方案。", "批量设置方案", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            using (BatchSchemeEditForm f = new BatchSchemeEditForm(_currentCustomer, all))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                foreach (SchemeRecord s in f.CheckedSchemes)
                {
                    if (f.ChangeGroup)
                        s.Group = f.GroupValue.Length == 0 ? "" : SchemeGrouping.Register(_currentCustomer, f.GroupValue);
                    if (f.ChangeCommonGroup)
                        s.CommonGroup = f.CommonGroupValue.Length == 0 ? "" : CommonTagGrouping.Register(f.CommonGroupValue);
                    if (f.ChangeEnabled)
                    {
                        if (!s.Enabled && f.EnabledValue)
                        {
                            s.LastStatus = "未校验";
                            s.LastStatusReason = "批量启用，待重新校验";
                        }
                        s.Enabled = f.EnabledValue;
                    }
                    if (f.ChangePrinter)
                    {
                        AppSettings st = ManagerStore.LoadSchemeSettings(s);
                        st.PrinterName = f.PrinterValue;
                        ManagerStore.SaveSchemeSettings(s, st, false);
                    }
                    s.UpdatedAt = DateTime.Now;
                }
                try { ManagerStore.Save(); }
                catch (Exception ex) { Localization.ShowMessageBox(this, "保存批量设置失败：" + ex.Message, "批量设置方案", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
                _groupFilter.Reload(_currentCustomer);
                RefreshCustomerList();
                Host.SetOperation("已批量设置 " + f.CheckedSchemes.Count + " 个标签方案。");
            }
        }

        private void AddCustomer()
        {
            CustomerRecord c = new CustomerRecord();
            c.Code = ManagerStore.Data.NextCustomerCode();
            c.SortOrder = NextCustomerSortOrder();
            c.Enabled = true;
            using (CustomerEditForm f = new CustomerEditForm(c, true))
            {
                if (f.ShowDialog(this) == DialogResult.OK)
                {
                    ManagerStore.Data.Customers.Add(c);
                    ManagerStore.Save();
                    _selectedCustomerId = c.Id;
                    Host.RefreshQuickCustomers();
                    Host.RefreshSystemStatus();
                    Host.SetOperation("已新增客户：" + c.Name);
                    RefreshCustomerList();
                }
            }
        }

        private void EditCustomer()
        {
            if (_currentCustomer == null) return;
            using (CustomerEditForm f = new CustomerEditForm(_currentCustomer, false))
            {
                if (f.ShowDialog(this) == DialogResult.OK)
                {
                    ManagerStore.Save();
                    _selectedCustomerId = _currentCustomer.Id;
                    Host.RefreshQuickCustomers();
                    Host.RefreshSystemStatus();
                    Host.SetOperation("已保存客户信息：" + _currentCustomer.Name);
                    RefreshCustomerList();
                }
            }
        }

        private void DeleteCustomer()
        {
            if (_currentCustomer == null) return;
            DialogResult r = Localization.ShowMessageBox(this,
                "将删除客户“" + _currentCustomer.Name + "”及其所有标签方案配置。\r\n\r\n只删除本软件的配置，不会删除 Excel 和模板文件。\r\n确定继续吗？",
                "删除客户", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (r != DialogResult.Yes) return;
            string name = _currentCustomer.Name;
            List<SchemeRecord> ss = ManagerStore.Data.SchemesFor(_currentCustomer.Id);
            foreach (SchemeRecord s in ss)
            {
                try { ManagerStore.DeleteScheme(s); } catch { }
            }
            ManagerStore.Data.Customers.Remove(_currentCustomer);
            ManagerStore.Save();
            _selectedCustomerId = "";
            Host.RefreshQuickCustomers();
            Host.RefreshSystemStatus();
            Host.SetOperation("已删除客户配置：" + name);
            RefreshCustomerList();
        }

        private void ToggleCustomer()
        {
            if (_currentCustomer == null) return;
            _currentCustomer.Enabled = !_currentCustomer.Enabled;
            _currentCustomer.UpdatedAt = DateTime.Now;
            ManagerStore.Save();
            Host.RefreshQuickCustomers();
            Host.RefreshSystemStatus();
            Host.SetOperation((_currentCustomer.Enabled ? "已启用客户：" : "已停用客户：") + _currentCustomer.Name);
            RefreshCustomerList();
        }

        private void CopyCustomer()
        {
            if (_currentCustomer == null) return;
            CustomerRecord src = _currentCustomer;
            CustomerRecord copy = new CustomerRecord();
            copy.Code = ManagerStore.Data.NextCustomerCode();
            copy.Name = src.Name + " - 副本";
            copy.Notes = src.Notes;
            copy.Groups = new List<string>();
            if (src.Groups != null) foreach (string g in src.Groups) if (!string.IsNullOrEmpty(g)) copy.Groups.Add(g);
            copy.Enabled = src.Enabled;
            copy.SortOrder = NextCustomerSortOrder();
            List<SchemeRecord> srcSchemes = ManagerStore.Data.SchemesFor(src.Id);
            List<SchemeRecord> newSchemes = new List<SchemeRecord>();
            foreach (SchemeRecord os in srcSchemes)
            {
                SchemeRecord ns = new SchemeRecord();
                ns.CustomerId = copy.Id;
                ns.Name = os.Name;
                ns.Enabled = os.Enabled;
                ns.IsDefault = os.IsDefault;
                ns.Favorite = os.Favorite;
                ns.SortOrder = os.SortOrder;
                ns.Notes = os.Notes;
                ns.Group = os.Group;
                ns.CommonGroup = os.CommonGroup;
                ns.UseCount = 0;
                ns.LastUsedAt = DateTime.MinValue;
                ns.LastStatus = "未校验";
                ns.LastStatusReason = "新复制的方案，待校验";
                newSchemes.Add(ns);
                AppSettings st = ManagerStore.LoadSchemeSettings(os);
                ManagerStore.SaveSchemeSettings(ns, st, false);
            }
            ManagerStore.Data.Customers.Add(copy);
            ManagerStore.Data.Schemes.AddRange(newSchemes);
            ManagerStore.Save();
            _selectedCustomerId = copy.Id;
            Host.RefreshQuickCustomers();
            Host.RefreshSystemStatus();
            Host.SetOperation("已复制客户配置：" + copy.Name);
            RefreshCustomerList();
        }

        private void AddScheme()
        {
            if (_currentCustomer == null) return;
            SchemeRecord s = new SchemeRecord();
            s.CustomerId = _currentCustomer.Id;
            s.Name = "新标签方案";
            s.Enabled = true;
            s.SortOrder = ManagerStore.Data.SchemesFor(_currentCustomer.Id).Count;
            if (_groupFilter != null && _groupFilter.SelectedValue != SchemeGrouping.AllGroups && _groupFilter.SelectedValue.Length > 0)
                s.Group = _groupFilter.SelectedValue;
            using (SchemeEditorForm f = new SchemeEditorForm(_currentCustomer, s, true))
            {
                if (f.ShowDialog(this) == DialogResult.OK)
                {
                    Host.RefreshSystemStatus();
                    Host.SetOperation("已保存标签方案：" + s.Name + "（" + f.SavedStatus + "）");
                    RefreshCustomerList();
                }
            }
        }

        private void EditScheme(SchemeRecord s)
        {
            if (s == null) return;
            CustomerRecord c = ManagerStore.Data.FindCustomer(s.CustomerId);
            if (c == null) return;
            using (SchemeEditorForm f = new SchemeEditorForm(c, s, false))
            {
                if (f.ShowDialog(this) == DialogResult.OK)
                {
                    Host.RefreshSystemStatus();
                    Host.SetOperation("已保存标签方案：" + s.Name + "（" + f.SavedStatus + "）");
                    RefreshCustomerList();
                }
            }
        }

        private void CopyScheme(SchemeRecord src)
        {
            if (src == null) return;
            SchemeRecord copy = new SchemeRecord();
            copy.CustomerId = src.CustomerId;
            copy.Name = src.Name + " - 副本";
            copy.Enabled = src.Enabled;
            copy.IsDefault = false;
            copy.Favorite = src.Favorite;
            copy.SortOrder = ManagerStore.Data.SchemesFor(src.CustomerId).Count;
            copy.Notes = src.Notes;
            copy.Group = src.Group;
            copy.CommonGroup = src.CommonGroup;
            copy.LastStatus = "未校验";
            copy.LastStatusReason = "新复制的方案，待校验";
            AppSettings st = ManagerStore.LoadSchemeSettings(src);
            ManagerStore.SaveSchemeSettings(copy, st, false);
            ManagerStore.Data.Schemes.Add(copy);
            ManagerStore.Save();
            Host.RefreshSystemStatus();
            Host.SetOperation("已复制标签方案：" + copy.Name);
            RefreshCustomerList();
            using (SchemeEditorForm f = new SchemeEditorForm(ManagerStore.Data.FindCustomer(copy.CustomerId), copy, false))
            {
                if (f.ShowDialog(this) == DialogResult.OK)
                {
                    Host.RefreshSystemStatus();
                    Host.SetOperation("已保存标签方案：" + copy.Name + "（" + f.SavedStatus + "）");
                }
            }
            RefreshCustomerList();
        }

        private void SetDefaultScheme(SchemeRecord s)
        {
            if (s == null) return;
            foreach (SchemeRecord x in ManagerStore.Data.SchemesFor(s.CustomerId)) x.IsDefault = (x == s);
            ManagerStore.Save();
            Host.SetOperation("已设为默认方案：" + s.Name);
            RefreshCustomerList();
        }

        private void PositionRefreshThumbButton()
        {
            if (_btnRefreshThumbs == null || _btnRefreshThumbs.IsDisposed || _cardSizeBar == null || _cardSizeBar.LeftHost == null) return;
            _btnRefreshThumbs.Location = new Point(Math.Max(4, _cardSizeBar.LeftHost.ClientSize.Width - _btnRefreshThumbs.Width - 4), 4);
        }

        private void RefreshAllSchemeThumbnails()
        {
            if (_currentCustomer == null) return;
            List<SchemeRecord> schemes = ManagerStore.Data.SchemesFor(_currentCustomer.Id);
            if (schemes.Count == 0)
            {
                Localization.ShowMessageBox(this, Localization.T("thumb.refresh_none"), Localization.T("thumb.refresh_title"),
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            int ok = 0, skipped = 0, failed = 0;
            List<string> failures = new List<string>();
            this.Enabled = false;
            this.UseWaitCursor = true;
            try
            {
                for (int i = 0; i < schemes.Count; i++)
                {
                    SchemeRecord s = schemes[i];
                    Host.SetOperation(Localization.Format("thumb.refreshing", i + 1, schemes.Count, s.Name));
                    Application.DoEvents();
                    try
                    {
                        AppSettings settings = ManagerStore.LoadSchemeSettings(s);
                        SchemeValidationResult r = SchemeService.Validate(s, settings);
                        s.LastStatus = r.Status;
                        s.LastStatusReason = r.Reason ?? "";
                        ManagerStore.SaveSchemeSettings(s, settings, false);
                        if (ManagerStore.IsNormalStatus(r.Status))
                        {
                            string err;
                            if (SchemeThumbnailService.Generate(s, settings, r, out err)) ok++;
                            else { failed++; failures.Add(s.Name + "：" + err); }
                        }
                        else skipped++;
                    }
                    catch (Exception ex)
                    {
                        failed++;
                        failures.Add(s.Name + "：" + ex.Message);
                    }
                }
                ManagerStore.Save();
            }
            finally
            {
                this.UseWaitCursor = false;
                this.Enabled = true;
            }
            Host.RefreshSystemStatus();
            Host.SetOperation(Localization.Format("thumb.refresh_done", ok, skipped, failed));
            RefreshCustomerList();
            if (failed > 0)
            {
                int show = Math.Min(8, failures.Count);
                string detail = string.Join("\r\n", failures.GetRange(0, show).ToArray());
                if (failures.Count > show) detail += "\r\n…";
                string msg = Localization.Format("thumb.refresh_done", ok, skipped, failed) +
                             "\r\n\r\n" + Localization.T("thumb.refresh_failures") + "\r\n" + detail;
                Localization.ShowMessageBox(this, msg, Localization.T("thumb.refresh_title"),
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private void RefreshSchemeThumbnail(SchemeRecord s)
        {
            if (s == null) return;
            this.Cursor = Cursors.WaitCursor;
            try
            {
                AppSettings settings = ManagerStore.LoadSchemeSettings(s);
                SchemeValidationResult r = SchemeService.Validate(s, settings);
                s.LastStatus = r.Status;
                s.LastStatusReason = r.Reason ?? "";
                ManagerStore.SaveSchemeSettings(s, settings, false);
                ManagerStore.Save();
                if (ManagerStore.IsNormalStatus(r.Status))
                {
                    string err;
                    if (!SchemeThumbnailService.Generate(s, settings, r, out err))
                        Localization.ShowMessageBox(this, "缩略图刷新失败：" + err, "缩略图", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                else
                {
                    Localization.ShowMessageBox(this, "方案状态为「" + r.Status + "」，无法生成缩略图。\r\n" + (r.Reason ?? ""), "缩略图", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                Host.RefreshSystemStatus();
                Host.SetOperation("已刷新标签方案缩略图：" + s.Name);
                RefreshCustomerList();
            }
            catch (Exception ex)
            {
                Localization.ShowMessageBox(this, "刷新缩略图失败：" + ex.Message, "缩略图", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally { this.Cursor = Cursors.Default; }
        }

        private void DeleteScheme(SchemeRecord s)
        {
            if (s == null) return;
            DialogResult r = Localization.ShowMessageBox(this,
                "将删除标签方案“" + s.Name + "”的配置。\r\n不会删除 Excel、模板和原始数据文件。\r\n确定继续吗？",
                "删除标签方案", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (r != DialogResult.Yes) return;
            string name = s.Name;
            ManagerStore.DeleteScheme(s);
            Host.RefreshSystemStatus();
            Host.SetOperation("已删除标签方案配置：" + name);
            RefreshCustomerList();
        }

        private void OpenCurrentCustomerTemplates()
        {
            if (_currentCustomer == null) return;
            Host.OpenCustomer(_currentCustomer);
        }
    }
}
