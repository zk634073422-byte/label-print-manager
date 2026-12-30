using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class CommonTagsPage : ManagerPageBase
    {
        private TextBox _txtSearch;
        private ComboBox _cmbSort;
        private CheckBox _chkDefaultTop;
        private Label _lblResult;
        private FlowLayoutPanel _cards;
        private Label _lblEmpty;
        private int _lastMatchCount;
        private CardSizeBar _cardSizeBar;
        private SchemeGroupFilter _groupFilter;
        private int _builtCardWidth = -1;
        private int _builtCardsWidth = -1;
        private bool _handlingCardResize;
        private readonly HashSet<string> _collapsedCommonGroups = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public CommonTagsPage(ManagerShellForm host) : base(host)
        {
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 4;
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 66F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 48F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            this.Controls.Add(root);

            Panel header = new Panel();
            header.Dock = DockStyle.Fill;
            header.BackColor = ManagerTheme.PageBackground;
            Label title = ManagerTheme.MakeLabel("常用标签快捷打印", ManagerTheme.FontTitle, ManagerTheme.TextPrimary);
            title.Location = new Point(2, 2);
            header.Controls.Add(title);
            Label sub = ManagerTheme.MakeLabel("收藏的客户 + 模板会出现在这里；右键卡片可设置常用分组；点击“打印”直接加载对应 Excel、模板和打印机。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            sub.Location = new Point(4, 40);
            header.Controls.Add(sub);
            Button manage = ManagerTheme.MakeButton("管理常用标签", true);
            manage.Size = new Size(132, 32);
            manage.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            manage.Location = new Point(header.Width - 132, 4);
            manage.Click += delegate { Host.ShowManagement(false); };
            header.Controls.Add(manage);
            header.Resize += delegate { manage.Location = new Point(Math.Max(4, header.ClientSize.Width - 132), 4); };
            root.Controls.Add(header, 0, 0);

            Panel toolbar = new Panel();
            toolbar.Dock = DockStyle.Fill;
            toolbar.BackColor = ManagerTheme.PageBackground;
            Label ls = ManagerTheme.MakeLabel("搜索", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            ls.Location = new Point(2, 11);
            toolbar.Controls.Add(ls);
            _txtSearch = new TextBox();
            _txtSearch.Location = new Point(46, 7);
            _txtSearch.Size = new Size(300, 25);
            _txtSearch.TextChanged += delegate { RefreshCards(); };
            toolbar.Controls.Add(_txtSearch);
            Label lo = ManagerTheme.MakeLabel("排序", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            lo.Location = new Point(366, 11);
            toolbar.Controls.Add(lo);
            _cmbSort = new ComboBox();
            _cmbSort.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbSort.Items.AddRange(new object[] { Localization.Translate("最近使用"), Localization.Translate("使用频率最高"), Localization.Translate("名称") });
            _cmbSort.SelectedIndex = 0;
            _cmbSort.Location = new Point(408, 7);
            _cmbSort.Size = new Size(150, 25);
            _cmbSort.SelectedIndexChanged += delegate { RefreshCards(); };
            toolbar.Controls.Add(_cmbSort);
            _chkDefaultTop = new CheckBox();
            _chkDefaultTop.Text = "默认方案置顶";
            _chkDefaultTop.AutoSize = true;
            _chkDefaultTop.Checked = true;
            _chkDefaultTop.ForeColor = ManagerTheme.TextPrimary;
            _chkDefaultTop.Location = new Point(576, 9);
            _chkDefaultTop.CheckedChanged += delegate { RefreshCards(); };
            toolbar.Controls.Add(_chkDefaultTop);
            _lblResult = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblResult.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            toolbar.Controls.Add(_lblResult);
            toolbar.Resize += delegate { _lblResult.Location = new Point(Math.Max(680, toolbar.ClientSize.Width - 230), 11); };
            root.Controls.Add(toolbar, 0, 1);

            _cardSizeBar = new CardSizeBar("");
            _cardSizeBar.Dock = DockStyle.Fill;
            _cardSizeBar.LevelChanged += delegate { RefreshCards(); };
            _groupFilter = new SchemeGroupFilter();
            _groupFilter.Dock = DockStyle.Fill;
            _groupFilter.FilterChanged += delegate { RefreshCards(); };
            _groupFilter.ManageRequested += delegate { ManageCommonGroups(); };
            _cardSizeBar.LeftHost.Controls.Add(_groupFilter);
            root.Controls.Add(_cardSizeBar, 0, 2);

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
            _cards.FlowDirection = FlowDirection.LeftToRight;
            _cards.BackColor = ManagerTheme.PageBackground;
            _cards.Padding = new Padding(0, 2, 0, 24);
            _cards.Resize += delegate { OnCardsResize(); };
            _cards.ClientSizeChanged += delegate { OnCardsResize(); };
            root.Controls.Add(_cards, 0, 3);
            _lblEmpty = new Label();
            _lblEmpty.Dock = DockStyle.Fill;
            _lblEmpty.TextAlign = ContentAlignment.MiddleCenter;
            _lblEmpty.ForeColor = ManagerTheme.TextMuted;
            _lblEmpty.BackColor = ManagerTheme.PageBackground;
            root.Controls.Add(_lblEmpty, 0, 3);
            _lblEmpty.BringToFront();

        }

        public override void RefreshPage()
        {
            RefreshCards();
        }

        public void FocusSearch()
        {
            if (_txtSearch == null) return;
            _txtSearch.Focus();
            _txtSearch.SelectAll();
        }

        private void RefreshCards()
        {
            if (_cards == null) return;
            _groupFilter.ReloadForCommonTags();
            string groupKey = _groupFilter.SelectedValue;
            string keyword = (_txtSearch.Text ?? "").Trim();
            List<SchemeRecord> list = new List<SchemeRecord>();
            foreach (SchemeRecord s in ManagerStore.Data.Schemes)
            {
                if (!s.Enabled) continue;
                CustomerRecord c = ManagerStore.Data.FindCustomer(s.CustomerId);
                if (c == null || !c.Enabled) continue;
                if (groupKey != SchemeGrouping.AllGroups)
                {
                    bool groupMatch = groupKey.Length == 0
                        ? SchemeGrouping.Normalize(s.CommonGroup).Length == 0
                        : SchemeGrouping.Same(s.CommonGroup, groupKey);
                    if (!groupMatch) continue;
                }
                if (keyword.Length == 0 && !s.Favorite) continue;
                if (keyword.Length > 0)
                {
                    bool hit = (c.Name ?? "").IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0 ||
                               (c.Code ?? "").IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0 ||
                               (s.Name ?? "").IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0 ||
                               (s.Group ?? "").IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0 ||
                               (s.CommonGroup ?? "").IndexOf(keyword, StringComparison.OrdinalIgnoreCase) >= 0;
                    if (!hit) continue;
                }
                list.Add(s);
            }
            int sort = _cmbSort.SelectedIndex;
            list.Sort(delegate(SchemeRecord a, SchemeRecord b)
            {
                if (_chkDefaultTop.Checked && a.IsDefault != b.IsDefault) return a.IsDefault ? -1 : 1;
                if (sort == 1)
                {
                    int c = b.UseCount.CompareTo(a.UseCount);
                    if (c != 0) return c;
                }
                if (sort == 2) return string.Compare(a.Name, b.Name, StringComparison.CurrentCultureIgnoreCase);
                int t = b.LastUsedAt.CompareTo(a.LastUsedAt);
                if (t != 0) return t;
                return a.SortOrder.CompareTo(b.SortOrder);
            });
            _lastMatchCount = list.Count;
            int level = CardLayoutPreferences.Level;
            int cardWidth = CardLayoutPreferences.ComputeCardWidth(CardLayoutPreferences.UsableCardsWidth(_cards), level);
            int thumbHeight = CardLayoutPreferences.ThumbnailHeightForWidth(cardWidth);
            bool compact = CardLayoutPreferences.IsCompact(cardWidth);
            _builtCardWidth = cardWidth;
            _builtCardsWidth = _cards.ClientSize.Width;
            _cards.SuspendLayout();
            _cards.Controls.Clear();
            _cards.AutoScroll = false;
            int shown = Math.Min(10, list.Count);
            List<SchemeRecord> visible = list.GetRange(0, shown);
            List<string> groupNames = CommonTagGrouping.GetGroups();
            int namedGroupsWithCards = 0;
            if (groupKey == SchemeGrouping.AllGroups)
            {
                foreach (string g in groupNames)
                {
                    bool any = false;
                    foreach (SchemeRecord s0 in visible) if (SchemeGrouping.Same(s0.CommonGroup, g)) { any = true; break; }
                    if (any) namedGroupsWithCards++;
                }
            }
            if (groupKey == SchemeGrouping.AllGroups && namedGroupsWithCards > 0)
            {
                foreach (string g in groupNames)
                {
                    List<SchemeRecord> members = visible.FindAll(delegate(SchemeRecord x) { return SchemeGrouping.Same(x.CommonGroup, g); });
                    if (members.Count == 0) continue;
                    string collapseKey = "g:" + g.ToLowerInvariant();
                    bool collapsed = _collapsedCommonGroups.Contains(collapseKey);
                    Label h = CardLayoutPreferences.MakeGroupHeader((collapsed ? "▸ " : "▾ ") + g + "  ·  " + members.Count + " 个", CardLayoutPreferences.UsableCardsWidth(_cards));
                    h.Cursor = Cursors.Hand;
                    h.Click += delegate { if (!_collapsedCommonGroups.Add(collapseKey)) _collapsedCommonGroups.Remove(collapseKey); RefreshCards(); };
                    _cards.Controls.Add(h);
                    if (!collapsed) foreach (SchemeRecord s in members) AddCommonCard(s, cardWidth, thumbHeight, compact);
                }
                List<SchemeRecord> ungrouped = visible.FindAll(delegate(SchemeRecord x) { return SchemeGrouping.Normalize(x.CommonGroup).Length == 0; });
                if (ungrouped.Count > 0)
                {
                    string collapseKey = "g:__ungrouped__";
                    bool collapsed = _collapsedCommonGroups.Contains(collapseKey);
                    Label h = CardLayoutPreferences.MakeGroupHeader((collapsed ? "▸ " : "▾ ") + "未分组  ·  " + ungrouped.Count + " 个", CardLayoutPreferences.UsableCardsWidth(_cards));
                    h.ForeColor = ManagerTheme.TextMuted;
                    h.Cursor = Cursors.Hand;
                    h.Click += delegate { if (!_collapsedCommonGroups.Add(collapseKey)) _collapsedCommonGroups.Remove(collapseKey); RefreshCards(); };
                    _cards.Controls.Add(h);
                    if (!collapsed) foreach (SchemeRecord s in ungrouped) AddCommonCard(s, cardWidth, thumbHeight, compact);
                }
            }
            else
            {
                foreach (SchemeRecord s in visible) AddCommonCard(s, cardWidth, thumbHeight, compact);
            }
            if (_cards.Controls.Count > 0)
            {
                Panel bottomSpace = new Panel();
                bottomSpace.Height = 40;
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
            bool anyCard = false;
            foreach (Control c in _cards.Controls) if (c is SchemeCard) { anyCard = true; break; }
            if (shown > 0 && anyCard) CardLayoutPreferences.UpdatePerRow(_cards, _cardSizeBar);
            else _cardSizeBar.SetPerRow(0);
            _lblResult.Text = (keyword.Length > 0 ? "匹配 " + list.Count + " 个" : "常用 " + list.Count + " 个") + (list.Count > 10 ? " · 显示前 10 个" : "");
            _lblEmpty.Visible = list.Count == 0;
            if (list.Count == 0)
            {
                _lblEmpty.Text = keyword.Length > 0
                    ? "没有同时匹配客户名称、客户编码或模板方案的常用标签。"
                    : (groupKey != SchemeGrouping.AllGroups
                        ? "当前常用分组下没有标签。\r\n可以切换其他分组，或右键卡片设置常用分组。"
                        : "还没有常用标签。\r\n请在客户模板卡片页点击 ☆ 收藏，或到“客户与模板管理”中设置常用方案。");
                _lblEmpty.BringToFront();
            }

        }

        private void AddCommonCard(SchemeRecord s, int cardWidth, int thumbHeight, bool compact)
        {
            SchemeCard card = new SchemeCard(s, ManagerStore.Data.FindCustomer(s.CustomerId), cardWidth, false,
                false, false, thumbHeight, compact, true);
            card.PrintRequested += delegate(object sender, EventArgs e) { Host.OpenWorkspace(((SchemeCard)sender).Scheme); };
            card.PreviewRequested += delegate(object sender, EventArgs e) { SchemePreviewForm.ShowPreview(this, ((SchemeCard)sender).Scheme); };
            card.FavoriteChanged += delegate { RefreshCards(); Host.RefreshSystemStatus(); };
            card.ContextMenuStrip = BuildCommonTagMenu(s);
            card.CardSelected += delegate(object sender, EventArgs e)
            {
                foreach (Control c in _cards.Controls)
                {
                    SchemeCard sc = c as SchemeCard;
                    if (sc != null) sc.SelectedCard = (sc == sender);
                }
            };
            _cards.Controls.Add(card);
        }

        private void OnCardsResize()
        {
            if (_handlingCardResize || _cards == null) return;
            _handlingCardResize = true;
            try
            {
                int usable = CardLayoutPreferences.UsableCardsWidth(_cards);
                if (usable <= 0) return;
                int width = CardLayoutPreferences.ComputeCardWidth(usable, CardLayoutPreferences.Level);
                int cardsWidth = _cards.ClientSize.Width;
                if (_builtCardWidth > 0 && (width != _builtCardWidth || cardsWidth != _builtCardsWidth)) RefreshCards();
                else if (_cards.Controls.Count > 0) CardLayoutPreferences.UpdatePerRow(_cards, _cardSizeBar);
            }
            finally { _handlingCardResize = false; }
        }

        private ContextMenuStrip BuildCommonTagMenu(SchemeRecord s)
        {
            ContextMenuStrip m = new ContextMenuStrip();
            m.Items.Add(Localization.Translate("设置常用分组…"), null, delegate { AssignCommonGroup(s); });
            m.Items.Add(Localization.Translate("预览"), null, delegate { SchemePreviewForm.ShowPreview(this, s); });
            m.Items.Add(Localization.Translate("打印"), null, delegate { Host.OpenWorkspace(s); });
            return m;
        }

        private void AssignCommonGroup(SchemeRecord s)
        {
            using (CommonTagGroupPickerForm f = new CommonTagGroupPickerForm(s))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                s.CommonGroup = CommonTagGrouping.Register(f.SelectedGroup);
                try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox(this, "保存常用分组失败：" + ex.Message, "常用标签", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            }
            _groupFilter.ReloadForCommonTags();
            RefreshCards();
        }

        private void ManageCommonGroups()
        {
            using (CommonTagGroupManagerForm f = new CommonTagGroupManagerForm())
            {
                f.ShowDialog(this);
            }
            _groupFilter.ReloadForCommonTags();
            RefreshCards();
        }
    }
}
