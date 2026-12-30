using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace LabelTool
{
    public abstract class ManagerPageBase : UserControl
    {
        protected readonly ManagerShellForm Host;

        protected ManagerPageBase(ManagerShellForm host)
        {
            Host = host;
            Dock = DockStyle.Fill;
            BackColor = ManagerTheme.PageBackground;
            Font = ManagerTheme.FontNormal;
            AutoScaleMode = AutoScaleMode.None;
        }

        public virtual void RefreshPage() { }
    }

    /// <summary>
    /// Single-window shell for the integrated manager.  Printing itself is
    /// handled by the original MainForm, embedded as a child form so all
    /// existing Excel / BarTender / print rules remain intact.
    /// </summary>
    public class ManagerShellForm : Form
    {
        private const int WM_NCHITTEST = 0x84;
        private readonly List<NavButton> _navButtons = new List<NavButton>();
        private readonly Dictionary<string, NavButton> _navByKey = new Dictionary<string, NavButton>();
        private readonly List<CustomerRecord> _quickCustomers = new List<CustomerRecord>();
        private Panel _topBar;
        private Panel _navPanel;
        private Panel _quickBar;
        private Panel _contentHost;
        private Panel _bottomBar;
        private TableLayoutPanel _root;
        private TableLayoutPanel _middle;
        private TableLayoutPanel _mainColumn;
        private Label _lblAppTitle;
        private Label _lblVersion;
        private Label _lblPageName;
        private Button _btnSettings;
        private Button _btnHelp;
        private Button _btnMin;
        private Button _btnMax;
        private Button _btnClose;
        private ComboBox _cmbQuickCustomer;
        private Button _btnQuickManage;
        private PillLabel _pillQuickHealth;
        private Label _lblNavHealthDot;
        private Label _lblNavHealthText;
        private Label _lblNavHealthSub;
        private Label _lblBottomOp;
        private LinkLabel _lnkBottomLogs;
        private LinkLabel _lnkAuth;
        private Label _lblBottomHealth;
        private ManagerPageBase _currentPage;
        private string _currentKey = "";
        private string _currentCustomerId = "";
        private bool _dragging;
        private bool _maxRestorePending;
        private bool _snapArmed;
        private Rectangle _snapTarget = Rectangle.Empty;
        private Rectangle _snapScreenFrame = Rectangle.Empty;
        private Point _dragStartScreen;
        private Point _dragStartForm;
        private bool _closing;

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        public ManagerShellForm()
        {
            if (ManagerStore.Data == null) ManagerStore.Initialize();
            UiStateStore.Load();
            _currentCustomerId = UiStateStore.LastCustomerId ?? "";
            this.Text = Localization.T("app.window_title");
            try { this.Icon = AppIcon.Get(); } catch { }
            this.Font = ManagerTheme.FontNormal;
            this.AutoScaleMode = AutoScaleMode.None;
            this.FormBorderStyle = FormBorderStyle.None;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.ClientSize = new Size(1500, 900);
            this.MinimumSize = new Size(1260, 740);
            try
            {
                string saved = UiStateStore.WindowBounds ?? "";
                string[] parts = saved.Split(',');
                int x, y, w, h;
                if (parts.Length == 4 && int.TryParse(parts[0], out x) && int.TryParse(parts[1], out y) &&
                    int.TryParse(parts[2], out w) && int.TryParse(parts[3], out h) && w >= 1260 && h >= 740)
                {
                    Rectangle r = new Rectangle(x, y, w, h);
                    bool onScreen = false;
                    foreach (Screen s in Screen.AllScreens) if (s.WorkingArea.IntersectsWith(r)) { onScreen = true; break; }
                    if (onScreen)
                    {
                        this.StartPosition = FormStartPosition.Manual;
                        this.Bounds = r;
                    }
                }
            }
            catch { }
            this.BackColor = ManagerTheme.Primary;
            this.Padding = new Padding(5);
            this.KeyPreview = true;
            this.DoubleBuffered = true;
            try { this.MaximizedBounds = Screen.FromControl(this).WorkingArea; } catch { }
            BuildUi();
            RefreshQuickCustomers();
            RefreshSystemStatus();
            RefreshTrialStatus();
            this.Shown += delegate
            {
                try { this.MaximizedBounds = Screen.FromControl(this).WorkingArea; } catch { }
                if (UiStateStore.WindowMaximized) this.WindowState = FormWindowState.Maximized;
                string start = UiStateStore.LastPage ?? "common";
                if (start == "customer") { if (!string.IsNullOrEmpty(_currentCustomerId)) OpenCustomerById(_currentCustomerId); else Navigate("common"); }
                else if (start == "home" || start == "manage" || start == "printtool" || start == "pdfprint" || start == "logs" || start == "backup") Navigate(start);
                else Navigate("common");
            };
            this.Resize += new EventHandler(OnShellResize);
            this.FormClosing += new FormClosingEventHandler(OnShellClosing);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == (Keys.Control | Keys.F))
            {
                CommonTagsPage common = _currentPage as CommonTagsPage;
                if (common != null) { common.FocusSearch(); return true; }
                CustomerTemplatesPage customer = _currentPage as CustomerTemplatesPage;
                if (customer != null) { customer.FocusSearch(); return true; }
                ManagementPage manage = _currentPage as ManagementPage;
                if (manage != null) { manage.FocusSearch(); return true; }
                LogsPage logs = _currentPage as LogsPage;
                if (logs != null) { logs.FocusSearch(); return true; }
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ClassStyle |= 0x20000; // CS_DROPSHADOW
                return cp;
            }
        }

        public bool IsWorkspaceActive
        {
            get { return _currentKey == "workspace" && _currentPage is WorkspacePage; }
        }

        public string CurrentPageKey { get { return _currentKey; } }

        // ------------------------------------------------------------
        // Shell chrome
        // ------------------------------------------------------------
        private void BuildUi()
        {
            _root = new TableLayoutPanel();
            _root.Dock = DockStyle.Fill;
            _root.ColumnCount = 1;
            _root.RowCount = 3;
            _root.BackColor = ManagerTheme.PageBackground;
            _root.Margin = new Padding(0);
            _root.Padding = new Padding(0);
            _root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            _root.RowStyles.Add(new RowStyle(SizeType.Absolute, 56F));
            _root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            _root.RowStyles.Add(new RowStyle(SizeType.Absolute, 32F));

            _topBar = BuildTopBar();
            _root.Controls.Add(_topBar, 0, 0);

            _middle = new TableLayoutPanel();
            _middle.Dock = DockStyle.Fill;
            _middle.ColumnCount = 2;
            _middle.RowCount = 1;
            _middle.Margin = new Padding(0);
            _middle.Padding = new Padding(0);
            _middle.BackColor = ManagerTheme.PageBackground;
            _middle.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 210F));
            _middle.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            _middle.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            _navPanel = BuildNavPanel();
            _middle.Controls.Add(_navPanel, 0, 0);

            _mainColumn = new TableLayoutPanel();
            _mainColumn.Dock = DockStyle.Fill;
            _mainColumn.ColumnCount = 1;
            _mainColumn.RowCount = 2;
            _mainColumn.Margin = new Padding(0);
            _mainColumn.Padding = new Padding(0);
            _mainColumn.BackColor = ManagerTheme.PageBackground;
            _mainColumn.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            _mainColumn.RowStyles.Add(new RowStyle(SizeType.Absolute, 54F));
            _mainColumn.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            _quickBar = BuildQuickBar();
            _mainColumn.Controls.Add(_quickBar, 0, 0);

            _contentHost = new Panel();
            _contentHost.Dock = DockStyle.Fill;
            _contentHost.BackColor = ManagerTheme.PageBackground;
            _contentHost.Padding = new Padding(18, 14, 18, 14);
            _mainColumn.Controls.Add(_contentHost, 0, 1);
            _middle.Controls.Add(_mainColumn, 1, 0);

            _root.Controls.Add(_middle, 0, 1);
            _bottomBar = BuildBottomBar();
            _root.Controls.Add(_bottomBar, 0, 2);
            this.Controls.Add(_root);
        }

        private Panel BuildTopBar()
        {
            Panel bar = new Panel();
            bar.Dock = DockStyle.Fill;
            bar.BackColor = ManagerTheme.TopBar;
            bar.Margin = new Padding(0);

            _lblAppTitle = ManagerTheme.MakeLabel(Localization.T("app.title"), new Font("Microsoft YaHei UI", 13.5F, FontStyle.Bold, GraphicsUnit.Point), Color.White);
            _lblAppTitle.Location = new Point(18, 7);
            bar.Controls.Add(_lblAppTitle);

            _lblVersion = ManagerTheme.MakeLabel(AppInfo.Version + "  ·  " + AppInfo.BuildDate, new Font("Microsoft YaHei UI", 8.25F, FontStyle.Regular, GraphicsUnit.Point), Color.FromArgb(167, 194, 206));
            _lblVersion.Location = new Point(20, 34);
            bar.Controls.Add(_lblVersion);

            _lblPageName = ManagerTheme.MakeLabel("", new Font("Microsoft YaHei UI", 12F, FontStyle.Regular, GraphicsUnit.Point), Color.FromArgb(218, 236, 243));
            _lblPageName.Location = new Point(400, 16);
            _lblPageName.AutoSize = false;
            _lblPageName.AutoEllipsis = true;
            bar.Controls.Add(_lblPageName);

            _btnSettings = MakeTopTextButton(Localization.T("top.settings"));
            _btnSettings.Click += delegate { OpenManagerSettings(); };
            bar.Controls.Add(_btnSettings);
            _btnHelp = MakeTopTextButton(Localization.T("top.help"));
            _btnHelp.Click += delegate { OpenHelp(); };
            bar.Controls.Add(_btnHelp);

            _btnMin = MakeWindowButton("—");
            _btnMin.Click += delegate { this.WindowState = FormWindowState.Minimized; };
            bar.Controls.Add(_btnMin);
            _btnMax = MakeWindowButton("□");
            _btnMax.Click += delegate { ToggleMaximize(); };
            bar.Controls.Add(_btnMax);
            _btnClose = MakeWindowButton("✕");
            _btnClose.Click += delegate { this.Close(); };
            _btnClose.MouseEnter += delegate { _btnClose.BackColor = Color.FromArgb(192, 60, 62); };
            _btnClose.MouseLeave += delegate { _btnClose.BackColor = ManagerTheme.TopBar; };
            bar.Controls.Add(_btnClose);

            foreach (Control c in new Control[] { bar, _lblAppTitle, _lblVersion, _lblPageName })
            {
                c.MouseDown += new MouseEventHandler(OnTopBarMouseDown);
                c.MouseMove += new MouseEventHandler(OnTopBarMouseMove);
                c.MouseUp += new MouseEventHandler(OnTopBarMouseUp);
                c.DoubleClick += delegate { ToggleMaximize(); };
            }

            bar.Resize += delegate { LayoutTopBar(); };
            LayoutTopBar();
            return bar;
        }

        private Button MakeTopTextButton(string text)
        {
            Button b = new Button();
            b.Text = text;
            b.Font = ManagerTheme.FontNormal;
            b.ForeColor = ManagerTheme.TextOnDark;
            b.BackColor = ManagerTheme.TopBar;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 1;
            b.FlatAppearance.BorderColor = Color.FromArgb(132, 148, 162);
            b.FlatAppearance.MouseOverBackColor = Color.FromArgb(102, 118, 133);
            b.FlatAppearance.MouseDownBackColor = Color.FromArgb(70, 85, 99);
            b.Size = new Size(70, 30);
            b.Cursor = Cursors.Hand;
            b.TabStop = false;
            return b;
        }

        private Button MakeWindowButton(string text)
        {
            Button b = new Button();
            b.Text = text;
            b.Font = new Font("Microsoft YaHei UI", 12F, FontStyle.Regular, GraphicsUnit.Point);
            b.ForeColor = Color.White;
            b.BackColor = ManagerTheme.TopBar;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 0;
            b.FlatAppearance.MouseOverBackColor = Color.FromArgb(102, 118, 133);
            b.FlatAppearance.MouseDownBackColor = Color.FromArgb(70, 85, 99);
            b.Size = new Size(44, 56);
            b.Cursor = Cursors.Hand;
            b.TabStop = false;
            return b;
        }

        private void LayoutTopBar()
        {
            if (_topBar == null) return;
            int w = _topBar.ClientSize.Width;
            _btnClose.Location = new Point(w - 44, 0);
            _btnMax.Location = new Point(w - 88, 0);
            _btnMin.Location = new Point(w - 132, 0);
            _btnHelp.Location = new Point(w - 218, 13);
            _btnSettings.Location = new Point(w - 294, 13);
            _lblPageName.Location = new Point(Math.Min(405, Math.Max(300, w / 4)), 16);
            _lblPageName.Width = Math.Max(120, w - _lblPageName.Left - 315);
            _lblPageName.Height = 26;
        }

        private Panel BuildNavPanel()
        {
            Panel nav = new Panel();
            nav.Dock = DockStyle.Fill;
            nav.BackColor = ManagerTheme.NavBackground;
            nav.Margin = new Padding(0);
            nav.Padding = new Padding(0);

            AddNav(nav, "home", Localization.T("nav.home"), "\uE80F");
            AddNav(nav, "common", Localization.T("nav.common"), "\uE734");
            AddNav(nav, "manage", Localization.T("nav.manage"), "\uE77B");
            AddNav(nav, "printtool", Localization.T("nav.printtool"), "\uE749");
            AddNav(nav, "pdfprint", Localization.T("nav.pdf"), "\uE8A5");
            AddNav(nav, "logs", Localization.T("nav.logs"), "\uE8A5");
            AddNav(nav, "backup", Localization.T("nav.backup"), "\uE777");

            Panel status = new Panel();
            status.Dock = DockStyle.Bottom;
            status.Height = 76;
            status.BackColor = ManagerTheme.NavStatusBackground;
            status.Cursor = Cursors.Hand;
            _lblNavHealthDot = new Label();
            _lblNavHealthDot.Text = "●";
            _lblNavHealthDot.Font = new Font("Microsoft YaHei UI", 13F, FontStyle.Regular, GraphicsUnit.Point);
            _lblNavHealthDot.ForeColor = ManagerTheme.Success;
            _lblNavHealthDot.AutoSize = true;
            _lblNavHealthDot.Location = new Point(20, 14);
            _lblNavHealthDot.BackColor = Color.Transparent;
            status.Controls.Add(_lblNavHealthDot);
            _lblNavHealthText = new Label();
            _lblNavHealthText.Text = "系统正常";
            _lblNavHealthText.Font = ManagerTheme.FontBold;
            _lblNavHealthText.ForeColor = ManagerTheme.NavTextActive;
            _lblNavHealthText.AutoSize = true;
            _lblNavHealthText.Location = new Point(46, 12);
            _lblNavHealthText.BackColor = Color.Transparent;
            status.Controls.Add(_lblNavHealthText);
            _lblNavHealthSub = new Label();
            _lblNavHealthSub.Text = "";
            _lblNavHealthSub.Font = ManagerTheme.FontSmall;
            _lblNavHealthSub.ForeColor = ManagerTheme.NavTextMuted;
            _lblNavHealthSub.AutoSize = false;
            _lblNavHealthSub.Location = new Point(46, 35);
            _lblNavHealthSub.Size = new Size(150, 20);
            _lblNavHealthSub.AutoEllipsis = true;
            status.Controls.Add(_lblNavHealthSub);
            EventHandler healthClick = delegate
            {
                ShowManagement(ManagerStore.Data != null && ManagerStore.Data.CountAbnormalCustomers() > 0);
            };
            status.Click += healthClick;
            _lblNavHealthText.Click += healthClick;
            _lblNavHealthDot.Click += healthClick;
            _lblNavHealthSub.Click += healthClick;
            nav.Controls.Add(status);
            nav.Resize += delegate { LayoutNav(); };
            return nav;
        }

        private void AddNav(Panel nav, string key, string text, string glyph)
        {
            NavButton b = new NavButton(text, glyph);
            b.Height = 48;
            b.Width = nav.ClientSize.Width;
            b.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            b.AccessibleName = text;
            b.Click += delegate { Navigate(key); };
            nav.Controls.Add(b);
            _navButtons.Add(b);
            _navByKey[key] = b;
        }

        private void LayoutNav()
        {
            if (_navPanel == null) return;
            int y = 12;
            for (int i = 0; i < _navButtons.Count; i++)
            {
                NavButton b = _navButtons[i];
                if (!b.Visible) continue;
                b.Width = _navPanel.ClientSize.Width;
                b.Location = new Point(0, y);
                y += 50;
            }
        }

        private Panel BuildQuickBar()
        {
            Panel bar = new Panel();
            bar.Dock = DockStyle.Fill;
            bar.BackColor = ManagerTheme.Surface;
            bar.Margin = new Padding(0);
            bar.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(ManagerTheme.Border)) e.Graphics.DrawLine(p, 0, bar.Height - 1, bar.Width, bar.Height - 1);
            };

            Label lbl = ManagerTheme.MakeLabel(Localization.T("shell.quick_customer"), ManagerTheme.FontBold, ManagerTheme.TextPrimary);
            lbl.Location = new Point(18, 17);
            bar.Controls.Add(lbl);

            _cmbQuickCustomer = new ComboBox();
            _cmbQuickCustomer.Font = ManagerTheme.FontNormal;
            _cmbQuickCustomer.DropDownStyle = ComboBoxStyle.DropDown;
            _cmbQuickCustomer.AutoCompleteMode = AutoCompleteMode.SuggestAppend;
            _cmbQuickCustomer.AutoCompleteSource = AutoCompleteSource.ListItems;
            _cmbQuickCustomer.Location = new Point(120, 13);
            _cmbQuickCustomer.Width = 320;
            _cmbQuickCustomer.SelectionChangeCommitted += new EventHandler(OnQuickCustomerSelected);
            bar.Controls.Add(_cmbQuickCustomer);

            _btnQuickManage = ManagerTheme.MakeButton(Localization.T("shell.manage_customers"), false);
            _btnQuickManage.Size = new Size(142, 30);
            _btnQuickManage.Location = new Point(452, 11);
            _btnQuickManage.Click += delegate { ShowManagement(false); };
            bar.Controls.Add(_btnQuickManage);

            _pillQuickHealth = new PillLabel(Localization.T("shell.config_ok"), ManagerTheme.SuccessSoft, ManagerTheme.Success);
            _pillQuickHealth.Size = new Size(128, 24);
            _pillQuickHealth.Cursor = Cursors.Hand;
            _pillQuickHealth.Click += delegate { ShowManagement(ManagerStore.Data != null && ManagerStore.Data.CountAbnormalCustomers() > 0); };
            bar.Controls.Add(_pillQuickHealth);

            bar.Resize += delegate
            {
                _pillQuickHealth.Location = new Point(Math.Max(610, bar.ClientSize.Width - _pillQuickHealth.Width - 18), 15);
            };
            return bar;
        }

        private Panel BuildBottomBar()
        {
            Panel bar = new Panel();
            bar.Dock = DockStyle.Fill;
            bar.BackColor = ManagerTheme.Surface;
            bar.Margin = new Padding(0);
            bar.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(ManagerTheme.Border)) e.Graphics.DrawLine(p, 0, 0, bar.Width, 0);
            };

            TableLayoutPanel t = new TableLayoutPanel();
            t.Dock = DockStyle.Fill;
            t.ColumnCount = 4;
            t.RowCount = 1;
            t.Margin = new Padding(0);
            t.Padding = new Padding(16, 0, 12, 0);
            t.BackColor = ManagerTheme.Surface;
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 46F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 13F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 27F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 14F));
            t.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            _lblBottomOp = new Label();
            _lblBottomOp.Text = Localization.T("shell.recent_prefix") + Localization.T("shell.ready");
            _lblBottomOp.Dock = DockStyle.Fill;
            _lblBottomOp.TextAlign = ContentAlignment.MiddleLeft;
            _lblBottomOp.ForeColor = ManagerTheme.TextMuted;
            _lblBottomOp.AutoEllipsis = true;
            _lblBottomOp.Font = ManagerTheme.FontSmall;
            t.Controls.Add(_lblBottomOp, 0, 0);

            _lnkBottomLogs = new LinkLabel();
            _lnkBottomLogs.Text = Localization.T("shell.bottom_logs");
            _lnkBottomLogs.Dock = DockStyle.Fill;
            _lnkBottomLogs.TextAlign = ContentAlignment.MiddleLeft;
            _lnkBottomLogs.Font = ManagerTheme.FontSmall;
            _lnkBottomLogs.LinkColor = ManagerTheme.PrimaryLight;
            _lnkBottomLogs.Click += delegate { Navigate("logs"); };
            t.Controls.Add(_lnkBottomLogs, 1, 0);

            _lnkAuth = new LinkLabel();
            _lnkAuth.Text = "";
            _lnkAuth.Dock = DockStyle.Fill;
            _lnkAuth.TextAlign = ContentAlignment.MiddleRight;
            _lnkAuth.Font = ManagerTheme.FontSmall;
            _lnkAuth.LinkColor = ManagerTheme.TextMuted;
            _lnkAuth.Click += delegate { OpenActivation(); };
            t.Controls.Add(_lnkAuth, 2, 0);

            _lblBottomHealth = new Label();
            _lblBottomHealth.Text = Localization.T("shell.bottom_status_prefix") + Localization.T("shell.bottom_status_ok");
            _lblBottomHealth.Dock = DockStyle.Fill;
            _lblBottomHealth.TextAlign = ContentAlignment.MiddleRight;
            _lblBottomHealth.Font = ManagerTheme.FontSmall;
            _lblBottomHealth.ForeColor = ManagerTheme.Success;
            t.Controls.Add(_lblBottomHealth, 3, 0);
            bar.Controls.Add(t);
            return bar;
        }

        // ------------------------------------------------------------
        // Window chrome
        // ------------------------------------------------------------
        private void OnTopBarMouseDown(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            _snapTarget = Rectangle.Empty;
            HideSnapPreview();
            _maxRestorePending = this.WindowState == FormWindowState.Maximized;
            _snapArmed = !_maxRestorePending;
            _dragging = true;
            _dragStartScreen = Cursor.Position;
            _dragStartForm = this.Location;
        }

        private void OnTopBarMouseMove(object sender, MouseEventArgs e)
        {
            if (!_dragging) return;
            Point p = Cursor.Position;
            if (_maxRestorePending)
            {
                int dx = Math.Abs(p.X - _dragStartScreen.X);
                int dy = p.Y - _dragStartScreen.Y;
                if (dx < 6 && Math.Abs(dy) < 6) return;
                RestoreFromMaximizedForDrag(p);
                if (!_dragging) return;
            }
            if (!_snapArmed && p.Y > _dragStartScreen.Y + 24) _snapArmed = true;
            this.Location = new Point(_dragStartForm.X + p.X - _dragStartScreen.X, _dragStartForm.Y + p.Y - _dragStartScreen.Y);
            if (_snapArmed)
            {
                Rectangle target = ComputeSnapTarget(p);
                if (target != _snapTarget)
                {
                    _snapTarget = target;
                    ShowSnapPreview(target);
                }
            }
        }

        private void OnTopBarMouseUp(object sender, MouseEventArgs e)
        {
            if (!_dragging) return;
            _dragging = false;
            _maxRestorePending = false;
            _snapArmed = false;
            Rectangle target = _snapTarget;
            _snapTarget = Rectangle.Empty;
            HideSnapPreview();
            if (!target.IsEmpty) ApplySnapTarget(target);
        }

        private void RestoreFromMaximizedForDrag(Point cursor)
        {
            Rectangle restore = this.RestoreBounds;
            if (restore.Width < this.MinimumSize.Width) restore.Width = this.MinimumSize.Width;
            if (restore.Height < this.MinimumSize.Height) restore.Height = this.MinimumSize.Height;
            Screen scr = Screen.FromPoint(_dragStartScreen);
            Rectangle wa = scr.WorkingArea;
            double ratio = 0.5;
            if (wa.Width > 0) ratio = (double)(_dragStartScreen.X - wa.Left) / wa.Width;
            if (ratio < 0.05) ratio = 0.05;
            if (ratio > 0.95) ratio = 0.95;
            int x = cursor.X - (int)Math.Round(restore.Width * ratio);
            int y = cursor.Y - 16;
            this.WindowState = FormWindowState.Normal;
            this.Bounds = new Rectangle(x, y, restore.Width, restore.Height);
            _dragStartScreen = cursor;
            _dragStartForm = this.Location;
            _maxRestorePending = false;
            _snapArmed = false;
        }

        private Rectangle ComputeSnapTarget(Point cursor)
        {
            Screen scr = Screen.FromPoint(cursor);
            Rectangle wa = scr.WorkingArea;
            const int Edge = 10;
            bool left = cursor.X <= wa.Left + Edge;
            bool right = cursor.X >= wa.Right - Edge - 1;
            bool top = cursor.Y <= wa.Top + Edge;
            bool bottom = cursor.Y >= wa.Bottom - Edge - 1;
            int halfW = wa.Width / 2;
            int halfH = wa.Height / 2;
            Rectangle target = Rectangle.Empty;
            if (top && left) target = new Rectangle(wa.Left, wa.Top, halfW, halfH);
            else if (top && right) target = new Rectangle(wa.Right - halfW, wa.Top, halfW, halfH);
            else if (bottom && left) target = new Rectangle(wa.Left, wa.Bottom - halfH, halfW, halfH);
            else if (bottom && right) target = new Rectangle(wa.Right - halfW, wa.Bottom - halfH, halfW, halfH);
            else if (top) target = wa;
            else if (left) target = new Rectangle(wa.Left, wa.Top, halfW, wa.Height);
            else if (right) target = new Rectangle(wa.Right - halfW, wa.Top, halfW, wa.Height);
            if (target.IsEmpty) return Rectangle.Empty;
            bool fits = target.Width >= this.MinimumSize.Width && target.Height >= this.MinimumSize.Height;
            if (!fits)
            {
                // A quarter or half may be smaller than the app's usable
                // minimum on lower-resolution screens.  Top-edge drags still
                // maximize; corner drags fall back to a half when possible.
                if (top) return wa;
                if (bottom && (left || right))
                {
                    Rectangle side = left
                        ? new Rectangle(wa.Left, wa.Top, halfW, wa.Height)
                        : new Rectangle(wa.Right - halfW, wa.Top, halfW, wa.Height);
                    if (side.Width >= this.MinimumSize.Width && side.Height >= this.MinimumSize.Height) return side;
                }
                return Rectangle.Empty;
            }
            return target;
        }

        private void ShowSnapPreview(Rectangle target)
        {
            if (_snapScreenFrame == target) return;
            HideSnapPreview();
            if (target.IsEmpty) return;
            ControlPaint.DrawReversibleFrame(target, Color.White, FrameStyle.Thick);
            _snapScreenFrame = target;
        }

        private void HideSnapPreview()
        {
            if (!_snapScreenFrame.IsEmpty)
            {
                ControlPaint.DrawReversibleFrame(_snapScreenFrame, Color.White, FrameStyle.Thick);
                _snapScreenFrame = Rectangle.Empty;
            }
        }

        private void ApplySnapTarget(Rectangle target)
        {
            if (target.IsEmpty) return;
            Screen scr = Screen.FromPoint(new Point(target.Left + target.Width / 2, target.Top + target.Height / 2));
            Rectangle wa = scr.WorkingArea;
            if (target.Left == wa.Left && target.Top == wa.Top && target.Width == wa.Width && target.Height == wa.Height)
            {
                this.WindowState = FormWindowState.Maximized;
                return;
            }
            if (this.WindowState == FormWindowState.Maximized) this.WindowState = FormWindowState.Normal;
            this.Bounds = target;
        }

        private void ToggleMaximize()
        {
            if (this.WindowState == FormWindowState.Maximized) this.WindowState = FormWindowState.Normal;
            else this.WindowState = FormWindowState.Maximized;
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_NCHITTEST && this.WindowState == FormWindowState.Normal)
            {
                long lp = m.LParam.ToInt64();
                int x = (short)(lp & 0xFFFF);
                int y = (short)((lp >> 16) & 0xFFFF);
                Point p = this.PointToClient(new Point(x, y));
                int b = 6;
                bool left = p.X < b, right = p.X >= this.ClientSize.Width - b;
                bool top = p.Y < b, bottom = p.Y >= this.ClientSize.Height - b;
                if (top && left) { m.Result = (IntPtr)13; return; }
                if (top && right) { m.Result = (IntPtr)14; return; }
                if (bottom && left) { m.Result = (IntPtr)16; return; }
                if (bottom && right) { m.Result = (IntPtr)17; return; }
                if (left) { m.Result = (IntPtr)10; return; }
                if (right) { m.Result = (IntPtr)11; return; }
                if (top) { m.Result = (IntPtr)12; return; }
                if (bottom) { m.Result = (IntPtr)15; return; }
            }
            base.WndProc(ref m);
        }

        private void OnShellResize(object sender, EventArgs e)
        {
            if (this.WindowState == FormWindowState.Maximized)
            {
                if (this.Padding != new Padding(0)) this.Padding = new Padding(0);
            }
            else
            {
                if (this.Padding != new Padding(5)) this.Padding = new Padding(5);
            }
            try { this.MaximizedBounds = Screen.FromControl(this).WorkingArea; } catch { }
            if (_btnMax != null) _btnMax.Text = this.WindowState == FormWindowState.Maximized ? "❐" : "□";
            LayoutTopBar();
        }

        private void OnShellClosing(object sender, FormClosingEventArgs e)
        {
            if (_closing) return;
            if (_currentPage is WorkspacePage)
            {
                if (!((WorkspacePage)_currentPage).ConfirmLeave())
                {
                    e.Cancel = true;
                    return;
                }
            }
            else if (_currentPage is FreePrintPage)
            {
                if (!((FreePrintPage)_currentPage).ConfirmLeave())
                {
                    e.Cancel = true;
                    return;
                }
            }
            _closing = true;
            try
            {
                SaveUiStateOnExit();
            }
            catch { }
            try { SchemeAutomation.Shutdown(); } catch { }
        }

        // ------------------------------------------------------------
        // Navigation
        // ------------------------------------------------------------
        public void Navigate(string key)
        {
            if (key == "workspace") return;
            ManagerPageBase page;
            switch (key)
            {
                case "home": page = new HomePage(this); break;
                case "common": page = new CommonTagsPage(this); break;
                case "printtool": page = new FreePrintPage(this); break;
                case "pdfprint": page = new PdfPrintPage(this); break;
                case "manage": page = new ManagementPage(this, false, _currentCustomerId); break;
                case "logs": page = new LogsPage(this); break;
                case "backup": page = new BackupPage(this); break;
                default: key = "common"; page = new CommonTagsPage(this); break;
            }
            NavigateTo(key, page, PageTitleFor(key));
        }

        public void ShowManagement(bool abnormalOnly)
        {
            ManagerPageBase page = new ManagementPage(this, abnormalOnly, _currentCustomerId);
            NavigateTo("manage", page, PageTitleFor("manage"));
        }

        public void OpenCustomer(CustomerRecord customer)
        {
            if (customer == null) return;
            _currentCustomerId = customer.Id;
            UiStateStore.LastCustomerId = customer.Id;
            SelectQuickCustomer(customer.Id);
            CustomerTemplatesPage page = new CustomerTemplatesPage(this, customer);
            NavigateTo("customer", page, Localization.T("page.customer_prefix") + customer.Name);
        }

        public void OpenCustomerById(string id)
        {
            CustomerRecord c = ManagerStore.Data.FindCustomer(id);
            if (c != null) OpenCustomer(c);
        }

        private string PageTitleFor(string key)
        {
            switch (key)
            {
                case "home": return Localization.T("page.home");
                case "common": return Localization.T("page.common");
                case "printtool": return Localization.T("page.printtool");
                case "pdfprint": return Localization.T("page.pdf");
                case "manage": return Localization.T("page.manage");
                case "logs": return Localization.T("page.logs");
                case "backup": return Localization.T("page.backup");
                case "workspace": return Localization.T("page.workspace");
                case "customer": return Localization.T("page.customer");
            }
            return "";
        }

        private void NavigateTo(string key, ManagerPageBase page, string title, bool workspaceConfirmed = false)
        {
            ManagerPageBase oldPage = _currentPage;
            if (oldPage != null)
            {
                if (oldPage is WorkspacePage)
                {
                    if (!workspaceConfirmed && !((WorkspacePage)oldPage).ConfirmLeave()) return;
                }
                else if (oldPage is FreePrintPage)
                {
                    if (!workspaceConfirmed && !((FreePrintPage)oldPage).ConfirmLeave()) return;
                }
            }
            _contentHost.SuspendLayout();
            _currentKey = key;
            _currentPage = page;
            _contentHost.Controls.Add(page);
            page.Dock = DockStyle.Fill;
            page.BringToFront();
            bool fullScreenPrint = key == "workspace" || key == "printtool";
            // The PDF print page does not use the customer picker, so its top
            // bar is hidden there only.  Other pages (and the navigation pane)
            // keep the normal layout.
            bool hideQuickBar = fullScreenPrint || key == "pdfprint";
            _mainColumn.RowStyles[0].Height = hideQuickBar ? 0F : 54F;
            _quickBar.Visible = !hideQuickBar;
            // The print workspace deliberately uses the full window width so
            // the data grid is 左右贯通.  The navigation comes back when the
            // operator returns to the catalogue / manager pages.
            _middle.ColumnStyles[0].Width = fullScreenPrint ? 0F : 210F;
            _navPanel.Visible = !fullScreenPrint;
            _middle.PerformLayout();
            _contentHost.Padding = fullScreenPrint ? new Padding(0) : new Padding(18, 14, 18, 14);
            _lblPageName.Text = "· " + (title ?? "");
            foreach (KeyValuePair<string, NavButton> kv in _navByKey)
            {
                kv.Value.Active = !fullScreenPrint && !(key == "customer") && kv.Key == key;
                kv.Value.Invalidate();
            }
            if (page is WorkspacePage) { _currentCustomerId = ((WorkspacePage)page).SchemeCustomerId; }
            else if (key == "customer")
            {
                CustomerTemplatesPage ctp = page as CustomerTemplatesPage;
                if (ctp != null) _currentCustomerId = ctp.Customer.Id;
            }
            // Give the new page its final size before populating it, otherwise
            // card widths are first calculated for the default tiny control
            // size and have to be rebuilt on the first resize event.
            _contentHost.PerformLayout();
            page.PerformLayout();
            // Populate the new page while the old one is still behind it.  The
            // old workspace (and its hidden BarTender bridge) is disposed only
            // after the new page is ready; this removes the blank flash and
            // the multi-second freeze on "返回模板选择".
            try
            {
                page.RefreshPage();
            }
            finally
            {
                _contentHost.ResumeLayout(true);
                if (oldPage != null)
                {
                    _contentHost.Controls.Remove(oldPage);
                    try { oldPage.Dispose(); } catch { }
                }
            }
        }

        /// <summary>
        /// Re-open the current scheme's workspace from its saved customer
        /// configuration.  Used by “恢复客户默认” after a temporary manual
        /// override of the Excel database or BarTender template.
        /// </summary>
        public void ReloadWorkspace(SchemeRecord scheme)
        {
            if (scheme == null) return;
            WorkspacePage old = _currentPage as WorkspacePage;
            if (old != null && !old.ConfirmLeave()) return;
            NavigateTo("workspace", new WorkspacePage(this, scheme),
                "打印工作区 · " + scheme.Name, true);
        }

        public void OpenWorkspace(SchemeRecord scheme)
        {
            if (scheme == null) return;
            if (!scheme.Enabled)
            {
                Localization.ShowMessageBox(this, "该模板方案已停用，不能打印。", AppInfo.Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            SchemeValidationResult validation = null;
            if (!string.Equals(scheme.LastStatus, "正常", StringComparison.Ordinal))
            {
                this.Cursor = Cursors.WaitCursor;
                try
                {
                    AppSettings settings = ManagerStore.LoadSchemeSettings(scheme);
                    validation = SchemeService.Validate(scheme, settings);
                    scheme.LastStatus = validation.Status;
                    scheme.LastStatusReason = validation.Reason ?? "";
                    ManagerStore.Save();
                }
                catch (Exception ex) { validation = new SchemeValidationResult { Status = "异常", Reason = ex.Message }; }
                finally { this.Cursor = Cursors.Default; }
                RefreshSystemStatus();
                RefreshQuickCustomers();
            }
            if (!string.Equals(scheme.LastStatus, "正常", StringComparison.Ordinal))
            {
                // Missing field mappings are only a warning: allow opening the
                // workspace so the operator can print with template defaults
                // after confirming the warning shown by the print button.
                if (string.Equals(scheme.LastStatus, "字段不匹配", StringComparison.Ordinal))
                {
                    // Continue into the workspace.
                }
                else
                {
                string reason = scheme.LastStatusReason;
                if (validation != null && !string.IsNullOrEmpty(validation.Reason)) reason = validation.Reason;
                Localization.ShowMessageBox(this, "该模板方案当前状态为「" + scheme.LastStatus + "」，已阻止打印。\r\n\r\n" + (reason ?? ""),
                    AppInfo.Title, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
                }
            }
            if (IsWorkspaceActive)
            {
                WorkspacePage old = _currentPage as WorkspacePage;
                if (old != null && old.SchemeId == scheme.Id) return;
            }
            SelectQuickCustomer(scheme.CustomerId);
            WorkspacePage page = new WorkspacePage(this, scheme);
            NavigateTo("workspace", page, "打印工作区 · " + scheme.Name);
        }

        // ------------------------------------------------------------
        // Quick customer selector
        // ------------------------------------------------------------
        public void RefreshQuickCustomers()
        {
            if (ManagerStore.Data == null) ManagerStore.Initialize();
            _quickCustomers.Clear();
            _cmbQuickCustomer.BeginUpdate();
            _cmbQuickCustomer.Items.Clear();
            List<CustomerRecord> list = new List<CustomerRecord>(ManagerStore.Data.Customers);
            list.Sort(delegate(CustomerRecord a, CustomerRecord b)
            {
                int c = a.SortOrder.CompareTo(b.SortOrder);
                if (c != 0) return c;
                return string.Compare(a.Code, b.Code, StringComparison.OrdinalIgnoreCase);
            });
            for (int i = 0; i < list.Count; i++)
            {
                if (!list[i].Enabled) continue;
                _quickCustomers.Add(list[i]);
                _cmbQuickCustomer.Items.Add(list[i].Code + "  ·  " + list[i].Name);
            }
            _cmbQuickCustomer.EndUpdate();
            SelectQuickCustomer(_currentCustomerId);
            _btnQuickManage.Enabled = true;
            RefreshQuickHealth();
        }

        private void SelectQuickCustomer(string customerId)
        {
            int idx = -1;
            for (int i = 0; i < _quickCustomers.Count; i++)
            {
                if (_quickCustomers[i].Id == customerId) { idx = i; break; }
            }
            if (_cmbQuickCustomer.SelectedIndex != idx) _cmbQuickCustomer.SelectedIndex = idx;
        }

        /// <summary>Record the customer the manager is showing without navigating.</summary>
        public void RememberCustomer(string customerId)
        {
            if (string.IsNullOrEmpty(customerId)) return;
            if (_currentCustomerId == customerId) return;
            _currentCustomerId = customerId;
            UiStateStore.LastCustomerId = customerId;
            SelectQuickCustomer(customerId);
        }

        private void OnQuickCustomerSelected(object sender, EventArgs e)
        {
            int idx = _cmbQuickCustomer.SelectedIndex;
            if (idx < 0 || idx >= _quickCustomers.Count) return;
            if (_quickCustomers[idx].Id == _currentCustomerId && _currentKey == "customer") return;
            if (_quickCustomers[idx].Id == _currentCustomerId && IsWorkspaceActive) return;
            OpenCustomer(_quickCustomers[idx]);
        }

        private void SaveUiStateOnExit()
        {
            UiStateStore.LastPage = _currentKey == "workspace" ? "customer" : (_currentKey ?? "common");
            UiStateStore.LastCustomerId = _currentCustomerId ?? "";
            Rectangle bounds = this.WindowState == FormWindowState.Normal ? this.Bounds : this.RestoreBounds;
            UiStateStore.WindowBounds = bounds.X + "," + bounds.Y + "," + bounds.Width + "," + bounds.Height;
            UiStateStore.WindowMaximized = this.WindowState == FormWindowState.Maximized;
            UiStateStore.Save();
        }

        private void RefreshQuickHealth()
        {
            if (ManagerStore.Data == null || _pillQuickHealth == null) return;
            int abnormal = ManagerStore.Data.CountAbnormalCustomers();
            int total = ManagerStore.Data.Customers.Count;
            if (abnormal > 0)
            {
                _pillQuickHealth.Text = abnormal + " 家异常";
                _pillQuickHealth.FillColor = ManagerTheme.WarningSoft;
                _pillQuickHealth.TextColor = ManagerTheme.Warning;
            }
            else if (total == 0)
            {
                _pillQuickHealth.Text = "暂无客户";
                _pillQuickHealth.FillColor = Color.FromArgb(235, 240, 244);
                _pillQuickHealth.TextColor = ManagerTheme.TextMuted;
            }
            else
            {
                _pillQuickHealth.Text = Localization.T("shell.config_ok");
                _pillQuickHealth.FillColor = ManagerTheme.SuccessSoft;
                _pillQuickHealth.TextColor = ManagerTheme.Success;
            }
            _pillQuickHealth.Invalidate();
        }

        public void RefreshSystemStatus()
        {
            if (ManagerStore.Data == null) return;
            int abnormal = ManagerStore.Data.CountAbnormalCustomers();
            int customers = ManagerStore.Data.Customers.Count;
            int schemes = ManagerStore.Data.Schemes.Count;
            string text = abnormal > 0 ? Localization.Format("shell.config_abnormal", abnormal) : (schemes == 0 ? Localization.T("shell.no_templates") : Localization.T("shell.system_ok"));
            Color color = abnormal > 0 ? ManagerTheme.Warning : (schemes == 0 ? ManagerTheme.NavTextMuted : ManagerTheme.Success);
            if (_lblNavHealthDot != null) _lblNavHealthDot.ForeColor = color;
            if (_lblNavHealthText != null)
            {
                _lblNavHealthText.Text = abnormal > 0 ? Localization.Format("shell.nav_health_abnormal", abnormal) : (schemes == 0 ? Localization.T("shell.nav_health_no_schemes") : Localization.T("shell.nav_health_ok"));
            _lblNavHealthText.ForeColor = abnormal > 0 ? Color.FromArgb(158, 94, 16) : ManagerTheme.NavTextActive;
            }
            if (_lblNavHealthSub != null) _lblNavHealthSub.Text = Localization.Format("shell.customer_scheme_summary", customers, schemes);
            if (_lblBottomHealth != null)
            {
                _lblBottomHealth.Text = Localization.T("shell.bottom_status_prefix") + (abnormal > 0 ? Localization.Format("shell.bottom_status_abnormal", abnormal) : (schemes == 0 ? Localization.T("shell.bottom_status_no_templates") : Localization.T("shell.bottom_status_ok")));
                _lblBottomHealth.ForeColor = abnormal > 0 ? ManagerTheme.Warning : (schemes == 0 ? ManagerTheme.TextMuted : ManagerTheme.Success);
            }
            RefreshQuickHealth();
        }

        public void RefreshTrialStatus()
        {
            TrialStatus s = TrialService.GetStatus();
            if (_lnkAuth == null) return;
            if (s.Activated)
            {
                _lnkAuth.Text = Localization.T("shell.auth_prefix") + (s.License.Expiry.HasValue ? Localization.Format("shell.auth_activated_until", s.License.Expiry.Value.ToString("yyyy-MM-dd")) : Localization.T("shell.auth_activated_forever"));
                _lnkAuth.LinkColor = ManagerTheme.Success;
            }
            else if (s.TrialActive)
            {
                _lnkAuth.Text = Localization.IsEnglish
                    ? Localization.Format("shell.auth_trial_until", s.LastTrialDay.ToString("yyyy-MM-dd"), s.DaysLeft)
                    : s.Label + " · " + Localization.T("shell.auth_click_activate");
                _lnkAuth.LinkColor = ManagerTheme.Warning;
            }
            else
            {
                _lnkAuth.Text = Localization.T("shell.auth_trial_ended");
                _lnkAuth.LinkColor = ManagerTheme.Danger;
            }
        }

        public void OpenActivation()
        {
            using (ActivationForm f = new ActivationForm())
            {
                if (f.ShowDialog(this) == DialogResult.OK)
                {
                    RefreshTrialStatus();
                    SetOperation("授权状态已更新。");
                }
            }
        }

        private void OpenManagerSettings()
        {
            using (ManagerSettingsForm f = new ManagerSettingsForm(this))
            {
                f.ShowDialog(this);
            }
            RefreshTrialStatus();
            RefreshSystemStatus();
        }

        private void OpenHelp()
        {
            using (ManagerHelpForm f = new ManagerHelpForm()) f.ShowDialog(this);
        }

        public void SetOperation(string message)
        {
            if (_lblBottomOp != null) _lblBottomOp.Text = Localization.T("shell.recent_prefix") + (message ?? "");
        }
    }
}
