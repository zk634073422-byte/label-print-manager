using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Windows.Forms;

namespace LabelTool
{
    public class SchemeCard : UserControl
    {
        private readonly SchemeRecord _scheme;
        private readonly CustomerRecord _customer;
        private readonly bool _showEdit;
        private readonly bool _showThumbnailRefresh;
        private readonly bool _allowDragReorder;
        private readonly int _thumbHeight;
        private readonly bool _compact;
        private static readonly Font ButtonSmallRegular = new Font("Microsoft YaHei UI", 7.25F, FontStyle.Regular, GraphicsUnit.Point);
        private static readonly Font ButtonSmallBold = new Font("Microsoft YaHei UI", 7.75F, FontStyle.Bold, GraphicsUnit.Point);
        private static readonly Font ButtonRegular = new Font("Microsoft YaHei UI", 8.25F, FontStyle.Regular, GraphicsUnit.Point);
        private static readonly Font ButtonBold = new Font("Microsoft YaHei UI", 9F, FontStyle.Bold, GraphicsUnit.Point);
        private static readonly Font TitleSmall = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Bold, GraphicsUnit.Point);
        private static readonly Font TitleRegular = new Font("Microsoft YaHei UI", 10.5F, FontStyle.Bold, GraphicsUnit.Point);
        private static readonly Font StarFont = new Font("Segoe UI Symbol", 16F, FontStyle.Regular, GraphicsUnit.Point);
        private static readonly Font RefreshFont = new Font("Segoe UI Symbol", 11F, FontStyle.Bold, GraphicsUnit.Point);
        private readonly ToolTip _tip = new ToolTip();
        private PictureBox _thumb;
        private PillLabel _status;
        private Label _star;
        private Label _titleLabel;
        private Label _metaPrinter;
        private Label _metaSource;
        private Button _btnPrint;
        private Button _btnPreview;
        private Button _btnEdit;
        private Button _btnRefreshThumb;
        private bool _selected;
        private bool _selectionMode;
        private CheckBox _chkSelect;
        private bool _dragArmed;
        private bool _dragActive;
        private Point _dragStartScreen;

        public event EventHandler PrintRequested;
        public event EventHandler PreviewRequested;
        public event EventHandler EditRequested;
        public event EventHandler FavoriteChanged;
        public event EventHandler CardSelected;
        public event EventHandler SelectionToggled;
        public event EventHandler ThumbnailRefreshRequested;
        public event EventHandler ReorderDropRequested;
        public Point LastDropScreenPoint;

        public SchemeRecord Scheme { get { return _scheme; } }
        public CustomerRecord Customer { get { return _customer; } }

        public bool SelectedCard
        {
            get { return _selected; }
            set
            {
                _selected = value;
                if (_chkSelect != null)
                {
                    _chkSelect.Checked = value;
                    _chkSelect.Visible = _selectionMode;
                }
                Invalidate();
            }
        }

        /// <summary>
        /// When enabled the card behaves as a multi-select tile: clicking the
        /// thumbnail or the card body toggles its checked state instead of
        /// focusing it, and a checkbox appears in the thumbnail corner.
        /// </summary>
        public bool SelectionMode
        {
            get { return _selectionMode; }
            set
            {
                if (_selectionMode == value) return;
                _selectionMode = value;
                if (_chkSelect != null)
                {
                    _chkSelect.Visible = value;
                    _chkSelect.Checked = _selected;
                    _chkSelect.BringToFront();
                }
                Invalidate();
            }
        }

        public SchemeCard(SchemeRecord scheme, CustomerRecord customer, int width, bool showEdit,
            bool showThumbnailRefresh = false, bool allowDragReorder = false, int thumbnailHeight = 96, bool compact = false,
            bool useCommonGroupLabel = false)
        {
            _scheme = scheme;
            _customer = customer;
            _showEdit = showEdit;
            _showThumbnailRefresh = showThumbnailRefresh;
            _allowDragReorder = allowDragReorder;
            _thumbHeight = Math.Max(56, thumbnailHeight);
            _compact = compact;
            Width = width;
            // Compact card: thumbnail + title + printer note + data-source note
            // (optional) + buttons.  Customer/group, size, last-used and
            // use-count lines were removed to keep the card short.
            Height = _thumbHeight + 116 + (_compact ? 0 : 19);
            Margin = new Padding(8, 8, 8, 8);
            BackColor = ManagerTheme.PageBackground;
            Font = ManagerTheme.FontNormal;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw | ControlStyles.UserPaint | ControlStyles.Selectable, true);
            BuildChildren();
            LayoutChildren();
            this.Resize += delegate { LayoutChildren(); };
            this.Click += delegate { OnCardBodyClick(); };
            this.MouseCaptureChanged += delegate
            {
                if (_dragActive && !this.Capture)
                {
                    _dragActive = false;
                    _dragArmed = false;
                    this.Cursor = Cursors.Default;
                }
            };
        }

        private void BuildChildren()
        {
            _thumb = new PictureBox();
            _thumb.BackColor = Color.FromArgb(246, 249, 251);
            _thumb.SizeMode = PictureBoxSizeMode.Zoom;
            _thumb.BorderStyle = BorderStyle.None;
            _thumb.Click += delegate { OnCardBodyClick(); };
            _thumb.DoubleClick += delegate { RaisePreview(); };
            this.Controls.Add(_thumb);
            string tp = ManagerStore.ThumbnailPath(_scheme.Id);
            if (File.Exists(tp))
            {
                try
                {
                    using (FileStream fs = new FileStream(tp, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    using (Image img = Image.FromStream(fs)) _thumb.Image = new Bitmap(img);
                }
                catch { _thumb.Image = null; }
            }
            if (_thumb.Image == null) _thumb.Image = BuildPlaceholder(Math.Max(120, Width - 24), _thumbHeight, _scheme, _customer);

            string badgeText = _scheme.Enabled ? (_scheme.LastStatus ?? "未校验") : "停用";
            PillLabel st = new PillLabel(badgeText, ManagerTheme.WarningSoft, ManagerTheme.Warning);
            if (_scheme.Enabled && ManagerStore.IsNormalStatus(_scheme.LastStatus)) { st.FillColor = ManagerTheme.SuccessSoft; st.TextColor = ManagerTheme.Success; }
            else if (_scheme.Enabled && string.Equals(_scheme.LastStatus, "异常", StringComparison.Ordinal)) { st.FillColor = ManagerTheme.DangerSoft; st.TextColor = ManagerTheme.Danger; }
            else if (string.Equals(badgeText, "停用", StringComparison.Ordinal)) { st.FillColor = Color.FromArgb(233, 237, 241); st.TextColor = ManagerTheme.TextMuted; }
            _status = st;
            _status.Cursor = Cursors.Default;
            this.Controls.Add(_status);

            _star = new Label();
            _star.AutoSize = false;
            _star.Size = new Size(28, 28);
            _star.TextAlign = ContentAlignment.MiddleCenter;
            _star.Font = StarFont;
            _star.Text = _scheme.Favorite ? "★" : "☆";
            _star.ForeColor = _scheme.Favorite ? Color.FromArgb(222, 155, 32) : Color.FromArgb(156, 168, 179);
            _star.BackColor = Color.White;
            _star.Cursor = Cursors.Hand;
            _star.Click += new EventHandler(OnFavoriteClick);
            this.Controls.Add(_star);

            _chkSelect = new CheckBox();
            _chkSelect.AutoSize = false;
            _chkSelect.Size = new Size(22, 22);
            _chkSelect.Text = "";
            _chkSelect.FlatStyle = FlatStyle.Flat;
            _chkSelect.BackColor = Color.White;
            _chkSelect.Cursor = Cursors.Hand;
            _chkSelect.Visible = false;
            _chkSelect.TabStop = false;
            _chkSelect.CheckedChanged += delegate
            {
                if (_chkSelect.Checked != _selected)
                {
                    _selected = _chkSelect.Checked;
                    Invalidate();
                    EventHandler h = SelectionToggled;
                    if (h != null) h(this, EventArgs.Empty);
                }
            };
            this.Controls.Add(_chkSelect);

            _titleLabel = new Label();
            _titleLabel.Text = _scheme.Name ?? "";
            _titleLabel.ForeColor = ManagerTheme.TextPrimary;
            _titleLabel.Font = TitleRegular;
            _titleLabel.AutoEllipsis = true;
            _titleLabel.BackColor = Color.Transparent;
            this.Controls.Add(_titleLabel);

            bool printerUnset = string.IsNullOrEmpty(_scheme.PrinterName);
            _metaPrinter = MakeMeta(printerUnset
                ? (_compact ? "打印机  未设默认，打印可选" : "打印机  未设默认，打印时可选择")
                : "打印机  " + _scheme.PrinterName);
            if (printerUnset) _metaPrinter.ForeColor = ManagerTheme.Warning;
            bool sourceUnset = string.IsNullOrEmpty(_scheme.ExcelPath);
            _metaSource = MakeMeta(sourceUnset ? "数据源  未设置" : "数据源  " + Path.GetFileName(_scheme.ExcelPath));
            if (sourceUnset) _metaSource.ForeColor = ManagerTheme.Warning;
            this.Controls.Add(_metaPrinter);
            this.Controls.Add(_metaSource);

            _btnPrint = ManagerTheme.MakeButton("打印", true);
            _btnPrint.Font = ButtonBold;
            _btnPrint.Click += delegate { RaisePrint(); };
            this.Controls.Add(_btnPrint);
            _btnPreview = ManagerTheme.MakeButton("预览", false);
            _btnPreview.Click += delegate { RaisePreview(); };
            this.Controls.Add(_btnPreview);
            _btnEdit = ManagerTheme.MakeButton("编辑", false);
            _btnEdit.Font = ButtonRegular;
            _btnEdit.Click += delegate { RaiseEdit(); };
            _btnEdit.Visible = _showEdit;
            this.Controls.Add(_btnEdit);
            _btnRefreshThumb = new Button();
            _btnRefreshThumb.Text = "↻";
            _btnRefreshThumb.Font = RefreshFont;
            _btnRefreshThumb.FlatStyle = FlatStyle.Flat;
            _btnRefreshThumb.FlatAppearance.BorderSize = 0;
            _btnRefreshThumb.FlatAppearance.MouseOverBackColor = ManagerTheme.AccentSoft;
            _btnRefreshThumb.BackColor = Color.White;
            _btnRefreshThumb.ForeColor = ManagerTheme.TextMuted;
            _btnRefreshThumb.Cursor = Cursors.Hand;
            _btnRefreshThumb.TabStop = false;
            _btnRefreshThumb.AccessibleName = "刷新缩略图";
            _btnRefreshThumb.Visible = _showThumbnailRefresh;
            _btnRefreshThumb.Click += delegate { RaiseThumbnailRefresh(); };
            this.Controls.Add(_btnRefreshThumb);
            // Controls.Add appends to the back of the z-order; the thumbnail
            // was added first, so explicitly bring the overlay badges above it.
            _status.BringToFront();
            _star.BringToFront();
            _btnRefreshThumb.BringToFront();
            if (_allowDragReorder)
            {
                this.MouseDown += OnDragMouseDown;
                this.MouseMove += OnDragMouseMove;
                this.MouseUp += OnDragMouseUp;
                AttachDragHandlers(this);
                _tip.SetToolTip(_titleLabel, "按住卡片拖动可调整标签方案的前后顺序");
            }

            bool normal = ManagerStore.IsNormalStatus(_scheme.LastStatus) && _scheme.Enabled;
            _btnPrint.Enabled = normal;
            if (!normal)
            {
                _btnPrint.BackColor = Color.FromArgb(190, 202, 211);
                _btnPrint.ForeColor = Color.White;
            }
            _tip.SetToolTip(_btnPrint, normal ? "进入打印工作区" : "当前方案状态异常，已阻止打印");
            _tip.SetToolTip(_status, string.IsNullOrEmpty(_scheme.LastStatusReason) ? _scheme.LastStatus : _scheme.LastStatusReason);
            _tip.SetToolTip(_btnPreview, "预览模板和数据");
            _tip.SetToolTip(_star, _scheme.Favorite ? "取消常用" : "设为常用标签");
            _tip.SetToolTip(_btnRefreshThumb, "重新生成这个方案的缩略图（需要模板、数据源和字段映射正常）");
            _tip.SetToolTip(_metaSource, string.IsNullOrEmpty(_scheme.ExcelPath) ? "尚未绑定 Excel 数据库" :
                "Excel：" + _scheme.ExcelPath + (string.IsNullOrEmpty(_scheme.SheetName) ? "" : "\r\n工作表：" + _scheme.SheetName));
        }

        private Label MakeMeta(string text)
        {
            Label l = new Label();
            l.Text = text;
            l.ForeColor = ManagerTheme.TextMuted;
            l.Font = ManagerTheme.FontSmall;
            l.AutoEllipsis = true;
            l.BackColor = Color.Transparent;
            return l;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                try { _tip.Dispose(); } catch { }
                try
                {
                    if (_thumb != null && _thumb.Image != null)
                    {
                        Image img = _thumb.Image;
                        _thumb.Image = null;
                        img.Dispose();
                    }
                }
                catch { }
                try
                {
                    if (ContextMenuStrip != null) ContextMenuStrip.Dispose();
                }
                catch { }
            }
            base.Dispose(disposing);
        }

        private void LayoutChildren()
        {
            int pad = 12;
            int w = Math.Max(80, Width - pad * 2);
            _thumb.Location = new Point(pad, pad);
            _thumb.Size = new Size(w, _thumbHeight);
            _status.Location = new Point(pad + 8, pad + 8);
            int sw = TextRenderer.MeasureText(_status.Text ?? "", _status.Font).Width + 18;
            _status.Size = new Size(sw, 22);
            _star.Location = new Point(Width - pad - 30, pad + 6);
            if (_chkSelect != null)
            {
                _chkSelect.Location = new Point(pad + 8, pad + _thumbHeight - 30);
                _chkSelect.Size = new Size(22, 22);
                _chkSelect.Visible = _selectionMode;
                _chkSelect.BringToFront();
            }

            int top = pad + _thumbHeight + 6;
            _titleLabel.Location = new Point(pad, top);
            _titleLabel.Size = new Size(_showThumbnailRefresh ? w - 30 : w, 25);
            _metaPrinter.Location = new Point(pad, top + 29);
            _metaPrinter.Size = new Size(w, 17);
            _metaSource.Visible = !_compact;
            _metaSource.Location = new Point(pad, top + 48);
            _metaSource.Size = new Size(w, 17);
            if (_btnRefreshThumb != null)
            {
                // A small icon to the right of the title row; it never covers
                // the template thumbnail.
                _btnRefreshThumb.Location = new Point(Width - pad - 24, top);
                _btnRefreshThumb.Size = new Size(24, 24);
            }
            bool tight = Width < 240;
            _titleLabel.Font = tight ? TitleSmall : TitleRegular;
            _btnEdit.Font = tight ? ButtonSmallRegular : ButtonRegular;
            _btnPreview.Font = tight ? ButtonSmallRegular : ButtonRegular;
            _btnPrint.Font = tight ? ButtonSmallBold : ButtonBold;
            int by = Height - 10 - 32;
            if (_showEdit)
            {
                _btnEdit.Visible = true;
                _btnEdit.Location = new Point(pad, by);
                int gap = 4;
                // 编辑 / 预览 / 打印 use exactly the same width.
                int buttonWidth = Math.Max(36, (w - gap * 2) / 3);
                int lastWidth = w - (buttonWidth + gap) * 2;
                _btnEdit.Size = new Size(buttonWidth, 32);
                _btnPreview.Location = new Point(pad + buttonWidth + gap, by);
                _btnPreview.Size = new Size(buttonWidth, 32);
                _btnPrint.Location = new Point(pad + (buttonWidth + gap) * 2, by);
                _btnPrint.Size = new Size(lastWidth, 32);
            }
            else
            {
                _btnEdit.Visible = false;
                _btnPrint.Location = new Point(pad, by);
                _btnPrint.Size = new Size((w - 6) / 2, 32);
                _btnPreview.Location = new Point(pad + _btnPrint.Width + 6, by);
                _btnPreview.Size = new Size(w - _btnPrint.Width - 6, 32);
            }
        }

        private void OnFavoriteClick(object sender, EventArgs e)
        {
            _scheme.Favorite = !_scheme.Favorite;
            _star.Text = _scheme.Favorite ? "★" : "☆";
            _star.ForeColor = _scheme.Favorite ? Color.FromArgb(222, 155, 32) : Color.FromArgb(156, 168, 179);
            _tip.SetToolTip(_star, _scheme.Favorite ? "取消常用" : "设为常用标签");
            try { ManagerStore.Save(); } catch (Exception ex) { Localization.ShowMessageBox("保存常用标签失败：" + ex.Message); }
            EventHandler h = FavoriteChanged;
            if (h != null) h(this, EventArgs.Empty);
        }

        private void RaisePrint()
        {
            EventHandler h = PrintRequested;
            if (h != null) h(this, EventArgs.Empty);
        }

        private void RaisePreview()
        {
            EventHandler h = PreviewRequested;
            if (h != null) h(this, EventArgs.Empty);
        }

        private void RaiseEdit()
        {
            EventHandler h = EditRequested;
            if (h != null) h(this, EventArgs.Empty);
        }

        private void RaiseThumbnailRefresh()
        {
            EventHandler h = ThumbnailRefreshRequested;
            if (h != null) h(this, EventArgs.Empty);
        }

        private void AttachDragHandlers(Control root)
        {
            foreach (Control c in root.Controls)
            {
                if (object.ReferenceEquals(c, _star) || c is ButtonBase) continue;
                c.MouseDown += OnDragMouseDown;
                c.MouseMove += OnDragMouseMove;
                c.MouseUp += OnDragMouseUp;
                if (c.HasChildren) AttachDragHandlers(c);
            }
        }

        private void OnDragMouseDown(object sender, MouseEventArgs e)
        {
            if (!_allowDragReorder || e.Button != MouseButtons.Left) return;
            _dragArmed = true;
            _dragStartScreen = Cursor.Position;
        }

        private void OnDragMouseMove(object sender, MouseEventArgs e)
        {
            if (!_allowDragReorder || !_dragArmed || _dragActive) return;
            Point p = Cursor.Position;
            if (Math.Abs(p.X - _dragStartScreen.X) < SystemInformation.DragSize.Width &&
                Math.Abs(p.Y - _dragStartScreen.Y) < SystemInformation.DragSize.Height) return;
            _dragArmed = false;
            _dragActive = true;
            // Use plain mouse capture instead of an OLE drag loop.  This is
            // reliable for a user control full of labels and thumbnails, and
            // the parent page receives one final drop event with the cursor
            // position in screen coordinates.
            this.Capture = true;
            this.Cursor = Cursors.SizeAll;
        }

        private void OnDragMouseUp(object sender, MouseEventArgs e)
        {
            if (_dragActive)
            {
                _dragActive = false;
                _dragArmed = false;
                try { this.Capture = false; } catch { }
                this.Cursor = Cursors.Default;
                LastDropScreenPoint = Cursor.Position;
                EventHandler h = ReorderDropRequested;
                if (h != null) h(this, EventArgs.Empty);
                return;
            }
            _dragArmed = false;
        }

        private void RaiseSelected()
        {
            EventHandler h = CardSelected;
            if (h != null) h(this, EventArgs.Empty);
        }

        private void OnCardBodyClick()
        {
            if (_selectionMode)
            {
                ToggleSelection();
                return;
            }
            RaiseSelected();
        }

        private void ToggleSelection()
        {
            _selected = !_selected;
            if (_chkSelect != null)
            {
                _chkSelect.Checked = _selected;
                _chkSelect.Visible = _selectionMode;
            }
            Invalidate();
            EventHandler h = SelectionToggled;
            if (h != null) h(this, EventArgs.Empty);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            Rectangle r = new Rectangle(1, 1, Width - 3, Height - 3);
            int d = 16;
            using (GraphicsPath path = RoundedRect(r, d))
            {
                using (SolidBrush b = new SolidBrush(ManagerTheme.Surface)) e.Graphics.FillPath(b, path);
                using (Pen p = new Pen(_selected ? ManagerTheme.Accent : ManagerTheme.Border, _selected ? 2F : 1F))
                    e.Graphics.DrawPath(p, path);
            }
        }

        public static GraphicsPath RoundedRect(Rectangle bounds, int radius)
        {
            int d = radius;
            GraphicsPath path = new GraphicsPath();
            if (d <= 0) { path.AddRectangle(bounds); return path; }
            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static Image BuildPlaceholder(int width, int height, SchemeRecord scheme, CustomerRecord customer)
        {
            Bitmap bmp = new Bitmap(Math.Max(120, width), Math.Max(50, height));
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.FromArgb(247, 250, 252));
                using (Pen border = new Pen(Color.FromArgb(221, 230, 236)))
                    g.DrawRectangle(border, 8, 8, bmp.Width - 17, bmp.Height - 17);
                using (Font f = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold))
                using (SolidBrush b = new SolidBrush(Color.FromArgb(64, 86, 102)))
                    g.DrawString("标签模板预览", f, b, 76, 18);
                using (Font fs = new Font("Microsoft YaHei UI", 8F))
                using (SolidBrush b = new SolidBrush(Color.FromArgb(122, 139, 151)))
                    g.DrawString(scheme != null && scheme.Enabled ? "待刷新缩略图" : "模板方案", fs, b, 77, 43);
                Random rnd = new Random(scheme == null ? 1 : scheme.Id.GetHashCode());
                int x = 23;
                int barBase = bmp.Height - 20;
                for (int i = 0; i < 66 && x < bmp.Width - 26; i++)
                {
                    int bw = rnd.Next(1, 4);
                    if (i % 2 == 0) g.FillRectangle(Brushes.DimGray, x, barBase, bw, 12);
                    x += bw + 1;
                }
            }
            return bmp;
        }
    }
}
