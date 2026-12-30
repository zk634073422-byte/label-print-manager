using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class CustomerTemplatesPage : ManagerPageBase
    {
        public readonly CustomerRecord Customer;
        private FlowLayoutPanel _cards;
        private TextBox _txtSearch;
        private ComboBox _cmbSort;
        private CheckBox _chkDefaultTop;
        private Label _lblCount;
        private Label _lblEmpty;
        private CardSizeBar _cardSizeBar;
        private SchemeGroupFilter _groupFilter;
        private Button _btnRefreshThumbs;
        private int _builtCardWidth = -1;
        private int _builtCardsWidth = -1;
        private bool _handlingCardResize;
        private readonly HashSet<string> _collapsedGroups = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private bool _selectionMode;
        private readonly HashSet<string> _selectedCardIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private Button _btnSelectMode;
        private Button _btnBatch;
        private Label _lblSelectHint;

        public CustomerTemplatesPage(ManagerShellForm host, CustomerRecord customer) : base(host)
        {
            Customer = customer;
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 5;
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 74F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 42F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 46F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 34F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            this.Controls.Add(root);

            Panel header = new Panel();
            header.Dock = DockStyle.Fill;
            header.Height = 74;
            header.BackColor = ManagerTheme.PageBackground;
            Label title = ManagerTheme.MakeLabel(customer.Name, ManagerTheme.FontTitle, ManagerTheme.TextPrimary);
            title.Location = new Point(2, 2);
            header.Controls.Add(title);
            Label sub = ManagerTheme.MakeLabel("客户编码  " + customer.Code + "    ·    " + customer.Notes, ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            sub.Location = new Point(4, 42);
            sub.AutoSize = false;
            sub.AutoEllipsis = true;
            sub.Width = 520;
            header.Controls.Add(sub);
            Button back = ManagerTheme.MakeButton("← 返回首页", false);
            back.Size = new Size(112, 30);
            back.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            back.Location = new Point(header.Width - 112, 4);
            back.Click += delegate { Host.Navigate("home"); };
            header.Controls.Add(back);
            Button manage = ManagerTheme.MakeButton("管理客户 / 模板", false);
            manage.Size = new Size(142, 30);
            manage.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            manage.Location = new Point(header.Width - 262, 4);
            manage.Click += delegate { Host.ShowManagement(false); };
            header.Controls.Add(manage);
            header.Resize += delegate
            {
                manage.Location = new Point(Math.Max(4, header.ClientSize.Width - 262), 4);
                back.Location = new Point(Math.Max(4, header.ClientSize.Width - 112), 4);
                sub.Width = Math.Max(80, header.ClientSize.Width - 290);
            };
            sub.Width = Math.Max(80, header.ClientSize.Width - 290);
            root.Controls.Add(header, 0, 0);

            Panel steps = new Panel();
            steps.Dock = DockStyle.Fill;
            steps.Height = 42;
            steps.BackColor = ManagerTheme.PageBackground;
            steps.Controls.Add(BuildStep(0, "1  客户选择", true, false));
            steps.Controls.Add(BuildArrow(112));
            steps.Controls.Add(BuildStep(140, "2  模板选择", false, true));
            steps.Controls.Add(BuildArrow(252));
            steps.Controls.Add(BuildStep(280, "3  开始打印", false, false));
            root.Controls.Add(steps, 0, 1);

            Panel toolbar = new Panel();
            toolbar.Dock = DockStyle.Fill;
            toolbar.Height = 46;
            toolbar.BackColor = ManagerTheme.PageBackground;
            Label ls = ManagerTheme.MakeLabel("搜索模板", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            ls.Location = new Point(2, 12);
            toolbar.Controls.Add(ls);
            _txtSearch = new TextBox();
            _txtSearch.Location = new Point(76, 8);
            _txtSearch.Size = new Size(260, 25);
            _txtSearch.TextChanged += delegate { RefreshPage(); };
            toolbar.Controls.Add(_txtSearch);
            Label lo = ManagerTheme.MakeLabel("排序", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            lo.Location = new Point(354, 12);
            toolbar.Controls.Add(lo);
            _cmbSort = new ComboBox();
            _cmbSort.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbSort.Location = new Point(396, 8);
            _cmbSort.Size = new Size(150, 25);
            _cmbSort.Items.AddRange(new object[] { Localization.Translate("最近使用"), Localization.Translate("使用频率最高"), Localization.Translate("名称") });
            _cmbSort.SelectedIndex = 0;
            _cmbSort.SelectedIndexChanged += delegate { RefreshPage(); };
            toolbar.Controls.Add(_cmbSort);
            _chkDefaultTop = new CheckBox();
            _chkDefaultTop.Text = "默认方案置顶";
            _chkDefaultTop.AutoSize = true;
            _chkDefaultTop.Checked = true;
            _chkDefaultTop.ForeColor = ManagerTheme.TextPrimary;
            _chkDefaultTop.Location = new Point(562, 10);
            _chkDefaultTop.CheckedChanged += delegate { RefreshPage(); };
            toolbar.Controls.Add(_chkDefaultTop);
            _btnSelectMode = ManagerTheme.MakeButton("多选", false);
            _btnSelectMode.Size = new Size(70, 26);
            _btnSelectMode.Location = new Point(680, 8);
            _btnSelectMode.Click += delegate { SetSelectionMode(!_selectionMode); };
            toolbar.Controls.Add(_btnSelectMode);
            _btnBatch = ManagerTheme.MakeButton("批量设置", true);
            _btnBatch.Size = new Size(86, 26);
            _btnBatch.Location = new Point(756, 8);
            _btnBatch.Visible = false;
            _btnBatch.Click += delegate { BatchEditSelected(); };
            toolbar.Controls.Add(_btnBatch);
            _lblSelectHint = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblSelectHint.AutoSize = false;
            _lblSelectHint.Size = new Size(260, 22);
            _lblSelectHint.Location = new Point(848, 11);
            toolbar.Controls.Add(_lblSelectHint);
            _lblCount = ManagerTheme.MakeLabel("", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            _lblCount.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            toolbar.Controls.Add(_lblCount);
            toolbar.Resize += delegate
            {
                _lblCount.Location = new Point(Math.Max(650, toolbar.ClientSize.Width - 160), 12);
            };
            root.Controls.Add(toolbar, 0, 2);

            _cardSizeBar = new CardSizeBar("");
            _cardSizeBar.Dock = DockStyle.Fill;
            _cardSizeBar.LevelChanged += delegate { RefreshPage(); };
            _groupFilter = new SchemeGroupFilter();
            _groupFilter.Dock = DockStyle.Fill;
            _groupFilter.FilterChanged += delegate { RefreshPage(); };
            _groupFilter.ManageRequested += delegate { ManageGroups(); };
            _cardSizeBar.LeftHost.Controls.Add(_groupFilter);
            _btnRefreshThumbs = ManagerTheme.MakeButton(Localization.T("thumb.refresh_all"), false);
            _btnRefreshThumbs.Height = 26;
            _btnRefreshThumbs.Width = Math.Max(126, TextRenderer.MeasureText(_btnRefreshThumbs.Text, _btnRefreshThumbs.Font).Width + 22);
            _btnRefreshThumbs.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            _btnRefreshThumbs.Click += delegate { RefreshAllTemplateThumbnails(); };
            _cardSizeBar.LeftHost.Controls.Add(_btnRefreshThumbs);
            _btnRefreshThumbs.BringToFront();
            _cardSizeBar.LeftHost.Resize += delegate { PositionRefreshThumbButton(); };
            PositionRefreshThumbButton();
            root.Controls.Add(_cardSizeBar, 0, 3);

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
            _cards.Padding = new Padding(0, 4, 0, 24);
            _cards.Resize += delegate { OnCardsResize(); };
            _cards.ClientSizeChanged += delegate { OnCardsResize(); };
            root.Controls.Add(_cards, 0, 4);
            _lblEmpty = new Label();
            _lblEmpty.Dock = DockStyle.Fill;
            _lblEmpty.TextAlign = ContentAlignment.MiddleCenter;
            _lblEmpty.ForeColor = ManagerTheme.TextMuted;
            _lblEmpty.Font = ManagerTheme.FontNormal;
            _lblEmpty.Text = "该客户暂无启用的标签方案。\r\n请到“客户与模板管理”中新增或启用方案。";
            _lblEmpty.Visible = false;
            root.Controls.Add(_lblEmpty, 0, 4);
            _lblEmpty.BringToFront();
        }

        private PillLabel BuildStep(int left, string text, bool completed, bool current)
        {
            Color fill = completed ? ManagerTheme.SuccessSoft : (current ? ManagerTheme.Primary : Color.FromArgb(232, 237, 241));
            Color fore = completed ? ManagerTheme.Success : (current ? Color.White : ManagerTheme.TextMuted);
            PillLabel p = new PillLabel(text, fill, fore);
            p.Location = new Point(left, 6);
            p.Size = new Size(102, 26);
            p.Font = new Font("Microsoft YaHei UI", 8.5F, current ? FontStyle.Bold : FontStyle.Regular, GraphicsUnit.Point);
            return p;
        }

        private Label BuildArrow(int left)
        {
            Label l = ManagerTheme.MakeLabel("→", ManagerTheme.FontNormal, ManagerTheme.TextMuted);
            l.Location = new Point(left, 9);
            return l;
        }

        public override void RefreshPage()
        {
            if (_cards == null || Customer == null) return;
            _groupFilter.Reload(Customer);
            string groupKey = _groupFilter.SelectedValue;
            string keyword = (_txtSearch.Text ?? "").Trim();
            List<SchemeRecord> list = new List<SchemeRecord>();
            foreach (SchemeRecord s in ManagerStore.Data.SchemesFor(Customer.Id))
            {
                if (!s.Enabled) continue;
                if (keyword.Length > 0 && (s.Name ?? "").IndexOf(keyword, StringComparison.OrdinalIgnoreCase) < 0) continue;
                if (groupKey != SchemeGrouping.AllGroups)
                {
                    bool groupMatch = groupKey.Length == 0
                        ? SchemeGrouping.Normalize(s.Group).Length == 0
                        : SchemeGrouping.Same(s.Group, groupKey);
                    if (!groupMatch) continue;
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
            int level = CardLayoutPreferences.Level;
            int cardWidth = CardLayoutPreferences.ComputeCardWidth(CardLayoutPreferences.UsableCardsWidth(_cards), level);
            int thumbHeight = CardLayoutPreferences.ThumbnailHeightForWidth(cardWidth);
            bool compact = CardLayoutPreferences.IsCompact(cardWidth);
            _builtCardWidth = cardWidth;
            _builtCardsWidth = _cards.ClientSize.Width;
            _cards.SuspendLayout();
            _cards.Controls.Clear();
            _cards.AutoScroll = false;
            List<string> groupNames = SchemeGrouping.GetGroups(Customer);
            int namedGroupsWithCards = 0;
            if (groupKey == SchemeGrouping.AllGroups)
            {
                foreach (string g in groupNames)
                {
                    bool any = false;
                    foreach (SchemeRecord s0 in list) if (SchemeGrouping.Same(s0.Group, g)) { any = true; break; }
                    if (any) namedGroupsWithCards++;
                }
            }
            if (groupKey == SchemeGrouping.AllGroups && namedGroupsWithCards > 0)
            {
                foreach (string g in groupNames)
                {
                    List<SchemeRecord> members = list.FindAll(delegate(SchemeRecord x) { return SchemeGrouping.Same(x.Group, g); });
                    if (members.Count == 0) continue;
                    string collapseKey = "g:" + g.ToLowerInvariant();
                    bool collapsed = _collapsedGroups.Contains(collapseKey);
                    Label h = CardLayoutPreferences.MakeGroupHeader((collapsed ? "▸ " : "▾ ") + g + "  ·  " + members.Count + " 个", CardLayoutPreferences.UsableCardsWidth(_cards));
                    h.Cursor = Cursors.Hand;
                    h.Click += delegate { if (!_collapsedGroups.Add(collapseKey)) _collapsedGroups.Remove(collapseKey); RefreshPage(); };
                    _cards.Controls.Add(h);
                    if (!collapsed) foreach (SchemeRecord s in members) AddTemplateCard(s, cardWidth, thumbHeight, compact);
                }
                List<SchemeRecord> ungrouped = list.FindAll(delegate(SchemeRecord x) { return SchemeGrouping.Normalize(x.Group).Length == 0; });
                if (ungrouped.Count > 0)
                {
                    string collapseKey = "g:__ungrouped__";
                    bool collapsed = _collapsedGroups.Contains(collapseKey);
                    Label h = CardLayoutPreferences.MakeGroupHeader((collapsed ? "▸ " : "▾ ") + "未分组  ·  " + ungrouped.Count + " 个", CardLayoutPreferences.UsableCardsWidth(_cards));
                    h.ForeColor = ManagerTheme.TextMuted;
                    h.Cursor = Cursors.Hand;
                    h.Click += delegate { if (!_collapsedGroups.Add(collapseKey)) _collapsedGroups.Remove(collapseKey); RefreshPage(); };
                    _cards.Controls.Add(h);
                    if (!collapsed) foreach (SchemeRecord s in ungrouped) AddTemplateCard(s, cardWidth, thumbHeight, compact);
                }
            }
            else
            {
                foreach (SchemeRecord s in list) AddTemplateCard(s, cardWidth, thumbHeight, compact);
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
            _lblCount.Text = "可用模板 " + list.Count + " 个";
            _lblEmpty.Visible = list.Count == 0;
            if (_lblEmpty.Visible) _lblEmpty.BringToFront();
            _lblEmpty.Text = keyword.Length > 0 ? "没有匹配的模板方案。" :
                (groupKey != SchemeGrouping.AllGroups ? "当前分组下没有启用的标签方案。\r\n可以切换其他分组，或在“客户与模板管理”中调整方案分组。" :
                "该客户暂无启用的标签方案。\r\n请到“客户与模板管理”中新增或启用方案。");
            bool anyCard = false;
            foreach (Control c in _cards.Controls) if (c is SchemeCard) { anyCard = true; break; }
            if (list.Count > 0 && anyCard) CardLayoutPreferences.UpdatePerRow(_cards, _cardSizeBar);
            else _cardSizeBar.SetPerRow(0);
        }

        public void FocusSearch()
        {
            if (_txtSearch == null) return;
            _txtSearch.Focus();
            _txtSearch.SelectAll();
        }

        private void SetSelectionMode(bool on)
        {
            _selectionMode = on;
            if (!on) _selectedCardIds.Clear();
            foreach (Control c in _cards.Controls)
            {
                SchemeCard card = c as SchemeCard;
                if (card == null) continue;
                card.SelectionMode = on;
                card.SelectedCard = on && _selectedCardIds.Contains(card.Scheme.Id);
            }
            if (_btnSelectMode != null) _btnSelectMode.Text = on ? "退出多选" : "多选";
            if (_btnBatch != null) _btnBatch.Visible = on;
            UpdateSelectionUi();
        }

        private void UpdateSelectionUi()
        {
            if (_lblSelectHint == null) return;
            if (!_selectionMode)
            {
                _lblSelectHint.Text = "";
                if (_btnBatch != null) _btnBatch.Visible = false;
                return;
            }
            if (_btnBatch != null)
            {
                _btnBatch.Visible = true;
                _btnBatch.Text = _selectedCardIds.Count > 0
                    ? "批量设置 (" + _selectedCardIds.Count + ")"
                    : "批量设置";
                _btnBatch.Enabled = _selectedCardIds.Count > 0;
            }
            _lblSelectHint.Text = _selectedCardIds.Count > 0
                ? "已选 " + _selectedCardIds.Count + " 个模板，点击“批量设置”修改分组/状态/打印机"
                : "点击模板卡片勾选，可一次选择多个";
        }

        private void BatchEditSelected()
        {
            List<SchemeRecord> all = ManagerStore.Data.SchemesFor(Customer.Id);
            if (all.Count == 0)
            {
                Localization.ShowMessageBox(this, "当前客户还没有可设置的标签方案。", "批量设置方案",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            List<SchemeRecord> preselect = new List<SchemeRecord>();
            for (int i = 0; i < all.Count; i++)
            {
                if (_selectedCardIds.Contains(all[i].Id)) preselect.Add(all[i]);
            }
            using (BatchSchemeEditForm f = new BatchSchemeEditForm(Customer, all, preselect))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                foreach (SchemeRecord s in f.CheckedSchemes)
                {
                    if (f.ChangeGroup)
                        s.Group = f.GroupValue.Length == 0 ? "" : SchemeGrouping.Register(Customer, f.GroupValue);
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
                catch (Exception ex)
                {
                    Localization.ShowMessageBox(this, "保存批量设置失败：" + ex.Message, "批量设置方案",
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                _selectedCardIds.Clear();
                _groupFilter.Reload(Customer);
                Host.SetOperation("已批量设置 " + f.CheckedSchemes.Count + " 个标签方案。");
                RefreshPage();
            }
        }

        private void PositionRefreshThumbButton()
        {
            if (_btnRefreshThumbs == null || _btnRefreshThumbs.IsDisposed || _cardSizeBar == null || _cardSizeBar.LeftHost == null) return;
            _btnRefreshThumbs.Location = new Point(Math.Max(4, _cardSizeBar.LeftHost.ClientSize.Width - _btnRefreshThumbs.Width - 4), 4);
        }

        private void RefreshAllTemplateThumbnails()
        {
            if (Customer == null) return;
            List<SchemeRecord> schemes = ManagerStore.Data.SchemesFor(Customer.Id);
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
            RefreshPage();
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

        private void AddTemplateCard(SchemeRecord s, int cardWidth, int thumbHeight, bool compact)
        {
            SchemeCard card = new SchemeCard(s, Customer, cardWidth, false, false, false, thumbHeight, compact);
            card.SelectionMode = _selectionMode;
            card.SelectedCard = _selectionMode && _selectedCardIds.Contains(s.Id);
            card.SelectionToggled += delegate(object sender, EventArgs e)
            {
                SchemeCard sc = sender as SchemeCard;
                if (sc == null || sc.Scheme == null) return;
                if (sc.SelectedCard) _selectedCardIds.Add(sc.Scheme.Id);
                else _selectedCardIds.Remove(sc.Scheme.Id);
                UpdateSelectionUi();
            };
            card.PrintRequested += delegate(object sender, EventArgs e) { Host.OpenWorkspace(((SchemeCard)sender).Scheme); };
            card.PreviewRequested += delegate(object sender, EventArgs e) { SchemePreviewForm.ShowPreview(this, ((SchemeCard)sender).Scheme); };
            card.FavoriteChanged += delegate { Host.RefreshSystemStatus(); };
            card.CardSelected += delegate(object sender, EventArgs e)
            {
                foreach (Control c in _cards.Controls)
                {
                    SchemeCard sc = c as SchemeCard;
                    if (sc != null) sc.SelectedCard = (sc == sender);
                }
            };
            card.ContextMenuStrip = BuildTemplateMenu(s);
            _cards.Controls.Add(card);
        }

        private ContextMenuStrip BuildTemplateMenu(SchemeRecord s)
        {
            ContextMenuStrip m = new ContextMenuStrip();
            m.Items.Add(Localization.Translate("设置客户分组…"), null, delegate { AssignSchemeGroup(s); });
            m.Items.Add(Localization.Translate("预览"), null, delegate { SchemePreviewForm.ShowPreview(this, s); });
            m.Items.Add(Localization.Translate("打印"), null, delegate { Host.OpenWorkspace(s); });
            return m;
        }

        private void AssignSchemeGroup(SchemeRecord s)
        {
            using (SchemeGroupPickerForm f = new SchemeGroupPickerForm(Customer, s))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                s.Group = SchemeGrouping.Register(Customer, f.SelectedGroup);
                try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox(this, "保存分组失败：" + ex.Message, "模板分组", MessageBoxButtons.OK, MessageBoxIcon.Error); return; }
            }
            _groupFilter.Reload(Customer);
            RefreshPage();
        }

        private void OnCardsResize()
        {
            if (_handlingCardResize || _cards == null || Customer == null) return;
            _handlingCardResize = true;
            try
            {
                int usable = CardLayoutPreferences.UsableCardsWidth(_cards);
                if (usable <= 0) return;
                int width = CardLayoutPreferences.ComputeCardWidth(usable, CardLayoutPreferences.Level);
                int cardsWidth = _cards.ClientSize.Width;
                if (_builtCardWidth > 0 && (width != _builtCardWidth || cardsWidth != _builtCardsWidth)) RefreshPage();
                else if (_cards.Controls.Count > 0) CardLayoutPreferences.UpdatePerRow(_cards, _cardSizeBar);
            }
            finally { _handlingCardResize = false; }
        }

        private void ManageGroups()
        {
            using (SchemeGroupManagerForm f = new SchemeGroupManagerForm(Customer))
            {
                f.ShowDialog(this);
            }
            _groupFilter.Reload(Customer);
            RefreshPage();
        }
    }
}
