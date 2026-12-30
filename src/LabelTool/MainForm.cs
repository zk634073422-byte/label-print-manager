using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Printing;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace LabelTool
{
    public class MainForm : Form
    {
        // ---------------- nested result types ----------------
        private class ExcelLoadResult
        {
            public SheetData Data;
            public string Path;
            public string Sheet;
            public bool ResetColumnOrder;
            public Exception Error;
        }

        private class TemplateLoadResult
        {
            public List<TemplateField> Fields;
            public string Path;
            public string Printer;
            public Exception Error;
        }

        private class PreviewArg
        {
            public string Template;
            public string Printer;
            public List<TemplateField> Fields;
            public string Output;
            public int Version;
        }

        private class PreviewResult
        {
            public Bitmap Image;
            public string Error;
        }

        private class PrintItem
        {
            public RowData Row;
            public int Copies;
            public int SerialCount = 1;
            public bool UsedDefault;
        }

        private class PrintContext
        {
            public string Template;
            public string Printer;
            public List<PrintItem> Items;
            public List<KeyValuePair<string, int>> FieldMap;
            public long TotalCopies;
            public int? SpeedToApply;
            public int? DensityToApply;
            public string Signature = "";
            public string ExcelPath = "";
            public string SheetName = "";
            public bool IsTest;
        }

        private class PrintResult
        {
            public bool Success = true;
            public string Error = "";
            public int CompletedRows;
            public long CompletedCopies;
            public int TotalRows;
            public long TotalCopies;
            public int FailedSourceRow;
            public bool ZebraApplied;
            public int? AppliedSpeed;
            public int? AppliedDensity;
            public bool Cancelled;
            public bool QueueVerificationUnavailable;
        }

        private class BufferedGrid : DataGridView
        {
            public BufferedGrid()
            {
                this.DoubleBuffered = true;
            }
        }

        private class AddRowButton : Button
        {
            public AddRowButton()
            {
                this.SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                              ControlStyles.ResizeRedraw | ControlStyles.UserPaint | ControlStyles.SupportsTransparentBackColor, true);
                this.FlatStyle = FlatStyle.Flat;
                this.BackColor = Color.White;
                this.TabStop = false;
                this.Cursor = Cursors.Hand;
            }
            protected override void OnPaint(PaintEventArgs pevent)
            {
                Graphics g = pevent.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (SolidBrush bg = new SolidBrush(this.BackColor)) g.FillRectangle(bg, this.ClientRectangle);
                Rectangle r = new Rectangle(1, 1, this.Width - 3, this.Height - 3);
                int d = 8;
                using (GraphicsPath path = new GraphicsPath())
                {
                    path.AddArc(r.Left, r.Top, d, d, 180, 90);
                    path.AddArc(r.Right - d, r.Top, d, d, 270, 90);
                    path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
                    path.AddArc(r.Left, r.Bottom - d, d, d, 90, 90);
                    path.CloseFigure();
                    using (SolidBrush fill = new SolidBrush(Color.White)) g.FillPath(fill, path);
                    using (Pen pen = new Pen(Color.FromArgb(148, 159, 172), 1f)) g.DrawPath(pen, path);
                }
                using (Pen p = new Pen(Accent, 1.6f))
                {
                    p.StartCap = LineCap.Round;
                    p.EndCap = LineCap.Round;
                    int cx = this.Width / 2;
                    int cy = this.Height / 2;
                    int half = 4;
                    g.DrawLine(p, cx - half, cy, cx + half, cy);
                    g.DrawLine(p, cx, cy - half, cx, cy + half);
                }
            }
        }

        // ---------------- state ----------------
        private AppSettings _settings;
        private LicenseInfo _license;
        private BarTenderBridge _bridge;
        private SheetData _data;
        private readonly List<int> _visibleRows = new List<int>();
        private string[] _searchBlob = new string[0];
        private Dictionary<string, int> _columnIndex = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        private readonly List<string> _templateFields = new List<string>();
        private readonly HashSet<string> _unusedTemplateFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private string _templatePath = "";
        private string _loadedTemplate = "";
        private string _loadedPrinter = "";
        private int _previewRequested;
        private bool _previewBusy;
        private bool _previewPending;
        private int _previewRunningVersion = -1;
        private Bitmap _previewImage;
        private string _zoomMode = "Fit";
        private bool _loadingExcel;
        private bool _openingTemplate;
        private bool _printing;
        private bool _suppressEvents;
        private bool _shown;
        private bool _closing;
        private bool _hasTempEdits;
        private enum PrintPopupPolicy { None, Confirm, All }
        private bool _multiSelectMode = false;
        private PrintPopupPolicy _popupPolicy = PrintPopupPolicy.All;
        private int _lastCheckedDataIndex = -1;
        private bool _printerDefaultsLoading;
        private int _printerDefaultsVersion;
        private bool _currentPrinterIsZebra;
        private bool _templateExternallyOpened;
        private string _lastTemplateError = "";
        private int? _printerDefaultSpeed;
        private int? _printerDefaultDensity;
        private DataGridViewCellStyle _modifiedCellStyle;
        private DataGridViewCellStyle _fallbackCellStyle;
        private DataGridViewCellStyle _modifiedFallbackCellStyle;
        private DataGridViewCellStyle _checkedCellStyle;
        private DataGridViewCellStyle _checkedFallbackCellStyle;
        private DataGridViewCellStyle _warningCellStyle;
        private DataGridViewCellStyle _warningFallbackCellStyle;
        private int _excelLoadVersion;
        private int _templateLoadVersion;
        private Timer _searchTimer;
        private Timer _previewTimer;
        private Timer _layoutSaveTimer;
        private System.Windows.Forms.Timer _uiTimer;
        private int _printCountCol = -1;
        private int _serialCountCol = -1;
        private int _selectedCount;
        private volatile bool _printCancelRequested;
        private bool _previewHoldAfterPrint;
        private bool _applyingColumnLayout;
        private int _menuColumnIndex = -1;
        private int _printerStatusVersion;
        private bool _defaultCopiesEnabled = true;
        private bool _showDefaultCopiesSetting = true;
        private readonly HashSet<int> _requiredSourceColumns = new HashSet<int>();
        private int _lastWarningRowIndex = -1;

        // ---------------- controls ----------------
        private Button _btnOpenExcel;
        private Button _btnOpenExcelExternal;
        private Button _btnReloadExcel;
        private Label _lblExcelPath;
        private Label _lblSheet;
        private ComboBox _cmbSheet;
        private Button _btnActivate;
        private Button _btnHelp;

        private TextBox _txtSearch;
        private ComboBox _cmbSearchColumn;
        private Button _btnClearSearch;
        private Label _lblCount;

        private Button _btnSelectAll;
        private Button _btnSelectNone;
        private Button _btnSettings;

        private BufferedGrid _grid;
        private Button _btnAddTemporaryRow;

        private Button _btnPrint;
        private Button _btnTestPrint;

        private ComboBox _cmbTemplate;
        private Button _btnBrowseTemplate;
        private Button _btnOpenTemplateExternal;
        private Button _btnReloadTemplate;
        private ComboBox _cmbPrinter;
        private ComboBox _cmbSpeed;
        private ComboBox _cmbDensity;
        private NumericUpDown _numDefaultCopies;
        private Button _btnMapping;
        private Button _btnMappingDetail;
        private Button _btnRefreshPreview;
        private Label _lblMapping;
        private Button _btnDefaultCopiesToggle;
        private Label _lblDefaultCopiesHint;
        private Label _lblDefaultCopies;
        private Control _defaultCopiesControl;
        private TableLayoutPanel _settingsPanel;
        private TableLayoutPanel _printOverview;
        private Label _lblOverviewRows;
        private Label _lblOverviewCopies;
        private readonly string _settingsFilePath;
        private readonly bool _embeddedWorkspace;
        private string _managedSchemeId = "";
        private string _managedCustomerName = "";
        private string _managedCustomerCode = "";
        private string _managedSchemeName = "";
        private Button _btnZoomIn;
        private Button _btnZoomOut;
        private Button _btnZoomFit;
        private Button _btnZoomAspect;
        private Label _lblPreviewCopies;
        private Panel _previewDock;
        private Control _previewArea;
        private CheckBox _chkFloatPreview;
        private Form _floatingPreviewForm;
        private bool _floatPreviewOn;
        private bool _switchingPreviewDock;
        private Rectangle _floatingPreviewBounds = Rectangle.Empty;
        private int _dockPreviewSplitter = -1;
        private CheckBox _chkFloatPrint;
        private Form _floatingPrintForm;
        private bool _floatPrintOn;
        private bool _switchingPrintDock;
        private Rectangle _floatingPrintBounds = Rectangle.Empty;
        private TableLayoutPanel _lowerArea;
        private CheckBox _chkFloatSettings;
        private Form _floatingSettingsForm;
        private bool _floatSettingsOn;
        private bool _switchingSettingsDock;
        private Rectangle _floatingSettingsBounds = Rectangle.Empty;
        private Label _settingsFloatHint;
        private Control _settingsHeaderRow;
        private CheckBox _chkFloatData;
        private Form _floatingDataForm;
        private bool _floatDataOn;
        private bool _switchingDataDock;
        private Rectangle _floatingDataBounds = Rectangle.Empty;
        private Label _dataFloatHint;

        private Panel _previewPanel;
        private PictureBox _picPreview;
        private Label _lblPlaceholder;

        private Label _statusLabel;
        private ProgressBar _progress;
        private Button _btnStopPrint;
        private Label _lblPrinterStatus;
        private SplitContainer _mainSplit;
        private SplitContainer _topSplit;
        private Panel _settingsHost;
        private Button _btnColumns;
        private ContextMenuStrip _columnMenu;
        private ToolTip _tip;

        private static readonly Color Accent = Color.FromArgb(0, 112, 204);
        private static readonly Color AccentDark = Color.FromArgb(0, 92, 172);
        private static readonly Color PageBack = Color.FromArgb(243, 245, 248);
        private static readonly Color SoftBorder = Color.FromArgb(218, 223, 230);
        private static readonly Color GrayText = Color.FromArgb(110, 118, 128);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);
        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        public MainForm() : this(null, false)
        {
        }

        public MainForm(string settingsFilePath, bool embeddedWorkspace)
        {
            _settingsFilePath = settingsFilePath;
            _embeddedWorkspace = embeddedWorkspace;
            _settings = string.IsNullOrEmpty(settingsFilePath) ? SettingsStore.Load() : SettingsStore.LoadFile(settingsFilePath);
            // The default copy count is always 1 on startup and is not remembered.
            _settings.DefaultCopies = 1;
            _defaultCopiesEnabled = _settings.DefaultCopiesEnabled;
            _showDefaultCopiesSetting = _settings.ShowDefaultCopiesSetting;
            _multiSelectMode = !string.Equals(_settings.SelectionMode, "Single", StringComparison.OrdinalIgnoreCase);
            _popupPolicy = ParsePopupPolicy(_settings.PrintPopupMode);
            _license = LicenseService.LoadSavedLicense();
            try
            {
                AppPaths.Log("Startup license valid=" + _license.Valid + " error=[" + _license.Error + "] machine=" + LicenseService.GetMachineCode());
            }
            catch { }
            _bridge = new BarTenderBridge();

            this.Text = AppInfo.Title;
            try { this.Icon = AppIcon.Get(); } catch { }
            this.ShowIcon = true;
            this.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            this.AutoScaleMode = AutoScaleMode.None;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.ClientSize = new Size(1480, 920);
            this.MinimumSize = new Size(1280, 720);
            this.BackColor = PageBack;
            this.KeyPreview = true;
            if (embeddedWorkspace)
            {
                this.TopLevel = false;
                this.FormBorderStyle = FormBorderStyle.None;
                this.ShowInTaskbar = false;
            }

            _zoomMode = _settings.ZoomMode;
            if (!IsZoomMode(_zoomMode)) _zoomMode = "Fit";

            BuildUi();
            ApplyDefaultCopiesVisibility();
            if (!embeddedWorkspace) LoadWindowBounds();
            PopulatePrinters();
            PopulateTemplateCombo();
            RefreshControlStates();
            UpdateActivationUi();
            UpdateSelectedCount();

            _searchTimer = new Timer();
            _searchTimer.Interval = 220;
            _searchTimer.Tick += new EventHandler(OnSearchTimerTick);

            _previewTimer = new Timer();
            _previewTimer.Interval = 180;
            _previewTimer.Tick += new EventHandler(OnPreviewTimerTick);

            _layoutSaveTimer = new Timer();
            _layoutSaveTimer.Interval = 450;
            _layoutSaveTimer.Tick += new EventHandler(OnColumnLayoutTimerTick);

            _uiTimer = new Timer();
            _uiTimer.Interval = 1200;
            _uiTimer.Tick += new EventHandler(OnUiTimerTick);

            this.Shown += new EventHandler(OnShownForm);
            this.FormClosing += new FormClosingEventHandler(OnFormClosing);
            this.FormClosed += new FormClosedEventHandler(OnFormClosed);
            this.KeyDown += new KeyEventHandler(OnFormKeyDown);
            this.Resize += new EventHandler(OnFormResize);
        }

        public bool IsPrintingNow
        {
            get { return _printing; }
        }

        public bool HasCheckedRows
        {
            get { return _selectedCount > 0; }
        }

        /// <summary>
        /// Leaving the workspace discards checked rows silently.  The caller
        /// has already verified that no print job is running.
        /// </summary>
        public void DiscardCheckedRows()
        {
            if (_data == null) return;
            ClearAllCheckedRows();
        }

        public string ManagedSchemeId
        {
            get { return _managedSchemeId; }
            set { _managedSchemeId = value ?? ""; }
        }

        public string ManagedCustomerName
        {
            get { return _managedCustomerName; }
            set { _managedCustomerName = value ?? ""; }
        }

        public string ManagedCustomerCode
        {
            get { return _managedCustomerCode; }
            set { _managedCustomerCode = value ?? ""; }
        }

        public string ManagedSchemeName
        {
            get { return _managedSchemeName; }
            set { _managedSchemeName = value ?? ""; }
        }

        public string CurrentExcelPath
        {
            get { return _settings == null ? "" : (_settings.ExcelPath ?? ""); }
        }

        public string CurrentTemplatePath
        {
            get { return _templatePath ?? ""; }
        }

        // ============================================================
        // UI construction
        // ============================================================

        private static Button MakeButton(string text, bool primary)
        {
            Button b = new Button();
            b.Text = text;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = primary ? 0 : 1;
            b.FlatAppearance.BorderColor = SoftBorder;
            b.BackColor = primary ? Accent : Color.White;
            b.ForeColor = primary ? Color.White : Color.FromArgb(45, 52, 62);
            b.FlatAppearance.MouseOverBackColor = primary ? AccentDark : Color.FromArgb(238, 243, 249);
            b.FlatAppearance.MouseDownBackColor = primary ? Color.FromArgb(0, 78, 146) : Color.FromArgb(225, 233, 242);
            b.UseVisualStyleBackColor = false;
            b.Cursor = Cursors.Hand;
            return b;
        }

        private static Label MakeLabel(string text)
        {
            Label l = new Label();
            l.Text = text;
            l.AutoSize = false;
            l.TextAlign = ContentAlignment.MiddleLeft;
            l.ForeColor = Color.FromArgb(55, 62, 72);
            return l;
        }

        private void BuildUi()
        {
            this.SuspendLayout();
            _tip = new ToolTip();

            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 2;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 60F));
            root.Margin = new Padding(0);
            root.Padding = new Padding(0);
            root.BackColor = PageBack;
            this.Controls.Add(root);

            Color splitterColor = Color.FromArgb(214, 220, 228);

            _mainSplit = new SplitContainer();
            _mainSplit.Dock = DockStyle.Fill;
            _mainSplit.Orientation = Orientation.Horizontal;
            _mainSplit.SplitterWidth = 6;
            _mainSplit.FixedPanel = FixedPanel.Panel1;
            _mainSplit.BackColor = splitterColor;
            _mainSplit.Panel1.BackColor = PageBack;
            _mainSplit.Panel2.BackColor = PageBack;
            root.Controls.Add(_mainSplit, 0, 0);

            _topSplit = new SplitContainer();
            _topSplit.Dock = DockStyle.Fill;
            _topSplit.Orientation = Orientation.Vertical;
            _topSplit.SplitterWidth = 6;
            _topSplit.FixedPanel = FixedPanel.Panel1;
            _topSplit.BackColor = splitterColor;
            _topSplit.Panel1.BackColor = PageBack;
            _topSplit.Panel2.BackColor = PageBack;
            _mainSplit.Panel1.Controls.Add(_topSplit);

            _lowerArea = new TableLayoutPanel();
            TableLayoutPanel lowerArea = _lowerArea;
            lowerArea.Dock = DockStyle.Fill;
            lowerArea.ColumnCount = 1;
            lowerArea.RowCount = 2;
            lowerArea.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            lowerArea.RowStyles.Add(new RowStyle(SizeType.Absolute, 50F));
            lowerArea.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            lowerArea.Margin = new Padding(0);
            lowerArea.Padding = new Padding(0);
            lowerArea.BackColor = PageBack;
            _mainSplit.Panel2.Controls.Add(lowerArea);

            Control settings = BuildSettingsPanel();
            _settingsPanel = settings as TableLayoutPanel;
            settings.Margin = new Padding(0);
            settings.Dock = DockStyle.None;
            settings.Anchor = AnchorStyles.Top | AnchorStyles.Left;
            _settingsHost = new Panel();
            _settingsHost.Dock = DockStyle.Fill;
            _settingsHost.AutoScroll = true;
            _settingsHost.BackColor = PageBack;
            _settingsHost.Resize += delegate { LayoutSettingsHost(_settingsHost, settings); PositionPrintOverview(); };
            _settingsHost.Scroll += delegate { PositionPrintOverview(); };
            _topSplit.Panel1.Padding = new Padding(8, 8, 4, 4);
            _topSplit.Panel1.Controls.Add(_settingsHost);
            _settingsHost.Controls.Add(settings);
            _printOverview = BuildPrintOverview();
            _printOverview.Visible = false;
            _settingsHost.Controls.Add(_printOverview);
            _printOverview.BringToFront();
            if (_btnTestPrint != null)
            {
                _settingsHost.Controls.Add(_btnTestPrint);
                _btnTestPrint.BringToFront();
            }

            Control preview = BuildPreviewArea();
            preview.Margin = new Padding(0);
            preview.Dock = DockStyle.Fill;
            _previewArea = preview;
            _previewDock = new Panel();
            _previewDock.Dock = DockStyle.Fill;
            _previewDock.Margin = new Padding(0);
            _previewDock.BackColor = Color.White;
            _previewDock.Controls.Add(preview);
            _topSplit.Panel2.Padding = new Padding(4, 8, 8, 4);
            _topSplit.Panel2.Controls.Add(_previewDock);

            Control filter = BuildFilterBar();
            filter.Margin = new Padding(0, 4, 0, 0);
            lowerArea.Controls.Add(filter, 0, 0);

            _grid = new BufferedGrid();
            _grid.Dock = DockStyle.Fill;
            _grid.Margin = new Padding(0, 0, 0, 0);
            _grid.VirtualMode = true;
            _grid.AllowUserToAddRows = false;
            _grid.AllowUserToDeleteRows = false;
            _grid.AllowUserToResizeRows = false;
            _grid.AllowUserToOrderColumns = true;
            _grid.AllowUserToResizeColumns = true;
            _grid.MultiSelect = false;
            _grid.SelectionMode = DataGridViewSelectionMode.CellSelect;
            _grid.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableWithoutHeaderText;
            _grid.RowHeadersVisible = false;
            _grid.BackgroundColor = Color.White;
            _grid.BorderStyle = BorderStyle.None;
            _grid.GridColor = Color.FromArgb(232, 235, 239);
            _grid.EnableHeadersVisualStyles = false;
            _grid.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.Single;
            _grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            _grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(244, 246, 249);
            _grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(55, 62, 72);
            _grid.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True;
            _grid.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
            _grid.ColumnHeadersDefaultCellStyle.SelectionBackColor = Color.FromArgb(244, 246, 249);
            _grid.ColumnHeadersDefaultCellStyle.SelectionForeColor = Color.FromArgb(55, 62, 72);
            _grid.ColumnHeadersDefaultCellStyle.Font = new Font(this.Font.FontFamily, 9F, FontStyle.Bold);
            _grid.ColumnHeadersDefaultCellStyle.Padding = new Padding(4, 2, 4, 2);
            _grid.DefaultCellStyle.Font = new Font(this.Font.FontFamily, 9F, FontStyle.Regular);
            _grid.DefaultCellStyle.ForeColor = Color.FromArgb(35, 40, 48);
            _grid.DefaultCellStyle.SelectionBackColor = Color.FromArgb(210, 229, 246);
            _grid.DefaultCellStyle.SelectionForeColor = Color.FromArgb(20, 25, 32);
            _grid.DefaultCellStyle.Padding = new Padding(4, 0, 4, 0);
            _grid.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(250, 251, 252);
            _grid.RowTemplate.Height = 27;
            _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            _grid.EditMode = DataGridViewEditMode.EditOnEnter;
            _grid.StandardTab = true;
            _grid.CellValueNeeded += new DataGridViewCellValueEventHandler(OnGridCellValueNeeded);
            _grid.CellValuePushed += new DataGridViewCellValueEventHandler(OnGridCellValuePushed);
            _grid.CellFormatting += new DataGridViewCellFormattingEventHandler(OnGridCellFormatting);
            _grid.CellToolTipTextNeeded += new DataGridViewCellToolTipTextNeededEventHandler(OnGridCellToolTipTextNeeded);
            _grid.CellPainting += new DataGridViewCellPaintingEventHandler(OnGridCellPainting);
            _grid.CellMouseClick += new DataGridViewCellMouseEventHandler(OnGridCellMouseClick);
            _grid.CellMouseEnter += new DataGridViewCellEventHandler(OnGridCellMouseEnter);
            _grid.CellMouseLeave += new DataGridViewCellEventHandler(OnGridCellMouseLeave);
            _grid.KeyDown += new KeyEventHandler(OnGridKeyDown);
            _grid.CurrentCellDirtyStateChanged += new EventHandler(OnGridDirtyStateChanged);
            _grid.SelectionChanged += new EventHandler(OnGridSelectionChanged);
            _grid.CurrentCellChanged += new EventHandler(OnGridCurrentCellChanged);
            _grid.CellMouseDown += new DataGridViewCellMouseEventHandler(OnGridCellMouseDown);
            _grid.ColumnDisplayIndexChanged += new DataGridViewColumnEventHandler(OnGridColumnDisplayIndexChanged);
            _grid.ColumnWidthChanged += new DataGridViewColumnEventHandler(OnGridColumnWidthChanged);
            _grid.ColumnHeaderMouseDoubleClick += new DataGridViewCellMouseEventHandler(OnGridColumnHeaderDoubleClick);
            _grid.DataError += new DataGridViewDataErrorEventHandler(delegate { });
            _columnMenu = new ContextMenuStrip();
            _columnMenu.Opening += new System.ComponentModel.CancelEventHandler(OnColumnMenuOpening);
            _grid.ContextMenuStrip = _columnMenu;
            _btnAddTemporaryRow = new AddRowButton();
            _btnAddTemporaryRow.Text = "＋";
            _btnAddTemporaryRow.Font = new Font("Microsoft YaHei UI", 12F, FontStyle.Bold);
            _btnAddTemporaryRow.ForeColor = Accent;
            _btnAddTemporaryRow.BackColor = Color.White;
            _btnAddTemporaryRow.FlatStyle = FlatStyle.Flat;
            _btnAddTemporaryRow.FlatAppearance.BorderColor = Color.FromArgb(190, 205, 220);
            _btnAddTemporaryRow.FlatAppearance.BorderSize = 1;
            _btnAddTemporaryRow.Size = new Size(22, 22);
            _btnAddTemporaryRow.TabStop = false;
            _btnAddTemporaryRow.Cursor = Cursors.Hand;
            _btnAddTemporaryRow.Click += delegate { AddTemporaryRow(); };
            _grid.Controls.Add(_btnAddTemporaryRow);
            _btnAddTemporaryRow.BringToFront();
            _grid.Layout += delegate { PositionAddTemporaryRowButton(); };
            _grid.Scroll += delegate { PositionAddTemporaryRowButton(); };
            _grid.RowsAdded += delegate { PositionAddTemporaryRowButton(); };
            _grid.RowsRemoved += delegate { PositionAddTemporaryRowButton(); };
            _grid.ClientSizeChanged += delegate { PositionAddTemporaryRowButton(); };
            if (_tip != null) _tip.SetToolTip(_btnAddTemporaryRow, Localization.T("row.add.tooltip"));
            lowerArea.Controls.Add(_grid, 0, 1);

            Control bottom = BuildBottomBar();
            root.Controls.Add(bottom, 0, 1);

            _modifiedCellStyle = new DataGridViewCellStyle(_grid.DefaultCellStyle);
            _modifiedCellStyle.BackColor = Color.FromArgb(255, 248, 207);
            _modifiedCellStyle.SelectionBackColor = Color.FromArgb(224, 224, 172);

            _fallbackCellStyle = new DataGridViewCellStyle(_grid.DefaultCellStyle);
            _fallbackCellStyle.ForeColor = Color.FromArgb(128, 135, 145);
            _fallbackCellStyle.SelectionForeColor = Color.FromArgb(95, 103, 113);
            _fallbackCellStyle.Font = new Font(_grid.DefaultCellStyle.Font, FontStyle.Italic);

            _modifiedFallbackCellStyle = new DataGridViewCellStyle(_modifiedCellStyle);
            _modifiedFallbackCellStyle.ForeColor = Color.FromArgb(128, 135, 145);
            _modifiedFallbackCellStyle.SelectionForeColor = Color.FromArgb(95, 103, 113);
            _modifiedFallbackCellStyle.Font = new Font(_modifiedCellStyle.Font, FontStyle.Italic);

            _checkedCellStyle = new DataGridViewCellStyle(_grid.DefaultCellStyle);
            _checkedCellStyle.BackColor = Color.FromArgb(226, 245, 229);
            _checkedCellStyle.SelectionBackColor = Color.FromArgb(198, 232, 204);

            _checkedFallbackCellStyle = new DataGridViewCellStyle(_fallbackCellStyle);
            _checkedFallbackCellStyle.BackColor = Color.FromArgb(226, 245, 229);
            _checkedFallbackCellStyle.SelectionBackColor = Color.FromArgb(198, 232, 204);

            _warningCellStyle = new DataGridViewCellStyle(_grid.DefaultCellStyle);
            _warningCellStyle.BackColor = Color.FromArgb(255, 223, 229);
            _warningCellStyle.SelectionBackColor = Color.FromArgb(247, 196, 205);

            _warningFallbackCellStyle = new DataGridViewCellStyle(_fallbackCellStyle);
            _warningFallbackCellStyle.BackColor = Color.FromArgb(255, 223, 229);
            _warningFallbackCellStyle.SelectionBackColor = Color.FromArgb(247, 196, 205);

            _tip.SetToolTip(_grid, "表格中的数据可以直接修改。修改只在本次导入中有效，不会写回 Excel；黄色单元格表示已临时修改。点击最左列整格即可勾选或取消。");
            _tip.SetToolTip(_lblExcelPath, string.IsNullOrEmpty(_settings.ExcelPath) ? "未打开 Excel" : _settings.ExcelPath);
            _tip.SetToolTip(_btnOpenExcel, "选择 Excel 数据文件。");
            _tip.SetToolTip(_btnOpenExcelExternal, "用 Excel/WPS 直接打开当前 Excel 文件进行修改。保存后请点击右侧的「重新读取」按钮。");
            _tip.SetToolTip(_btnReloadExcel, "重新读取 Excel 文件。会丢弃尚未写回 Excel 的临时修改。");
            _tip.SetToolTip(_btnBrowseTemplate, "选择 BarTender 标签模板。");
            _tip.SetToolTip(_btnOpenTemplateExternal, "用 BarTender 打开当前模板进行编辑。保存后点击旁边的 ↻ 按钮重新读取模板。");
            _tip.SetToolTip(_btnReloadTemplate, "重新读取当前模板（模板修改保存后点此刷新，无需重新选择）。");
            _tip.SetToolTip(_btnRefreshPreview, "重新读取模板并生成当前行的预览。");
            _tip.SetToolTip(_cmbTemplate, "选择最近的模板，或直接粘贴 .btw 模板路径后按回车。");
            _tip.SetToolTip(_cmbPrinter, "打印时使用的打印机。");
            _tip.SetToolTip(_cmbSpeed, "Zebra 打印速度（ips）。选择 Zebra 打印机后会自动读取打印机当前速度；也可以手工选择，打印时会写入打印机。");
            _tip.SetToolTip(_cmbDensity, "Zebra 打印浓度（0-30）。选择 Zebra 打印机后会自动读取打印机当前浓度；也可以手工选择，打印时会写入打印机。");
            _tip.SetToolTip(_numDefaultCopies, "默认打印份数（正整数，每次启动重置为 1）。只对已勾选且列表份数为空/无效的行生效。");
            _tip.SetToolTip(_btnDefaultCopiesToggle, "切换左上角默认打印份数的启用/停用状态；按钮会显示当前状态。停用后，只使用列表中的有效打印份数；空白或无效的勾选行会在打印前被阻止。");
            _tip.SetToolTip(_btnMapping, "把模板里的字段对应到数据列。同名会自动匹配。");
            _tip.SetToolTip(_btnMappingDetail, "查看模板字段与 Excel 列的完整对应关系，未匹配项会标红。");
        _tip.SetToolTip(_btnPrint, "打印所有勾选的行；每行份数优先取列表中的有效份数，已勾选且为空/无效时才使用默认份数。");
        _tip.SetToolTip(_btnTestPrint, "只打印当前预览行的 1 份、1 张样张；不弹确认框，不改变正式打印份数。");
            _tip.SetToolTip(_btnStopPrint, "停止当前批量打印：当前行完成后停止。");
            _tip.SetToolTip(_btnColumns, "显示或隐藏数据表中的列。表头也可以直接拖拽排序。");
            _tip.SetToolTip(_lblPrinterStatus, "所选打印机的 Windows 队列状态。");
            _tip.SetToolTip(_btnActivate, "点击查看本机机器码并输入激活码。");
            _tip.SetToolTip(_btnHelp, "打开使用说明。");
            _tip.SetToolTip(_btnZoomOut, "缩小标签预览。");
            _tip.SetToolTip(_btnZoomIn, "放大标签预览。");
            _tip.SetToolTip(_btnZoomFit, "让标签预览适应窗口。");
            _tip.SetToolTip(_btnZoomAspect, "仅悬浮标签预览时可用：按当前标签的宽高比调整悬浮窗大小。");

            this.ResumeLayout(true);
        }

        private static void LayoutSettingsHost(Panel host, Control settings)
        {
            if (host == null || settings == null || host.IsDisposed || settings.IsDisposed) return;
            int height = Math.Max(328, host.ClientSize.Height);
            bool needScroll = host.ClientSize.Height < 328;
            if (host.AutoScroll != needScroll) host.AutoScroll = needScroll;
            int width = host.ClientSize.Width;
            if (width < 10) return;
            if (settings.Width != width || settings.Height != height || settings.Left != 0 || settings.Top != 0)
            {
                settings.SetBounds(0, 0, width, height);
            }
        }

        private Label MakeSettingLabel(string text)
        {
            Label l = MakeLabel(text);
            l.Dock = DockStyle.Fill;
            l.TextAlign = ContentAlignment.MiddleRight;
            l.Margin = new Padding(0, 0, 6, 0);
            return l;
        }

        private Control BuildSettingsPanel()
        {
            TableLayoutPanel p = new TableLayoutPanel();
            p.Dock = DockStyle.Fill;
            p.ColumnCount = 5;
            p.RowCount = 9;
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90F));
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 486F));
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 76F));
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 220F));
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            p.RowStyles.Add(new RowStyle(SizeType.Absolute, 28F));
            for (int i = 1; i < 8; i++) p.RowStyles.Add(new RowStyle(SizeType.Absolute, 38F));
            p.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            p.Margin = new Padding(0);
            p.Padding = new Padding(10, 8, 10, 6);
            p.BackColor = Color.White;

            TableLayoutPanel headerRow = new TableLayoutPanel();
            headerRow.Dock = DockStyle.Fill;
            headerRow.ColumnCount = 2;
            headerRow.RowCount = 1;
            headerRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            headerRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 62F));
            headerRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            headerRow.Margin = new Padding(0);
            headerRow.Padding = new Padding(0);
            headerRow.BackColor = Color.White;
            Label header = new Label();
            header.Text = "数据与打印设置";
            header.Font = new Font(this.Font.FontFamily, 10F, FontStyle.Bold);
            header.ForeColor = Color.FromArgb(40, 47, 57);
            header.Dock = DockStyle.Fill;
            header.TextAlign = ContentAlignment.MiddleLeft;
            header.Margin = new Padding(0);
            headerRow.Controls.Add(header, 0, 0);
            _chkFloatSettings = new CheckBox();
            _chkFloatSettings.Text = "悬浮";
            _chkFloatSettings.Appearance = Appearance.Button;
            _chkFloatSettings.FlatStyle = FlatStyle.Flat;
            _chkFloatSettings.FlatAppearance.BorderSize = 1;
            _chkFloatSettings.FlatAppearance.BorderColor = Color.FromArgb(200, 207, 214);
            _chkFloatSettings.TextAlign = ContentAlignment.MiddleCenter;
            _chkFloatSettings.Font = new Font(this.Font.FontFamily, 8.5F, FontStyle.Regular);
            _chkFloatSettings.ForeColor = Color.FromArgb(60, 70, 82);
            _chkFloatSettings.BackColor = Color.White;
            _chkFloatSettings.Dock = DockStyle.Fill;
            _chkFloatSettings.Margin = new Padding(4, 2, 0, 2);
            _chkFloatSettings.TabStop = false;
            _chkFloatSettings.CheckedChanged += new EventHandler(OnFloatSettingsCheckedChanged);
            headerRow.Controls.Add(_chkFloatSettings, 1, 0);
            headerRow.MouseDown += new MouseEventHandler(OnFloatingSettingsMouseDown);
            header.MouseDown += new MouseEventHandler(OnFloatingSettingsMouseDown);
            _settingsHeaderRow = headerRow;
            p.Controls.Add(headerRow, 0, 0);
            p.SetColumnSpan(headerRow, 5);

            p.Controls.Add(MakeSettingLabel("数据库"), 0, 1);
            Control dataCtrl = BuildDataSelector();
            SetSettingFieldWidth(dataCtrl, 600);
            p.Controls.Add(dataCtrl, 1, 1);
            p.SetColumnSpan(dataCtrl, 3);

            p.Controls.Add(MakeSettingLabel("模板"), 0, 2);
            Control templateCtrl = BuildTemplateSelector();
            SetSettingFieldWidth(templateCtrl, 600);
            p.Controls.Add(templateCtrl, 1, 2);
            p.SetColumnSpan(templateCtrl, 3);

            p.Controls.Add(MakeSettingLabel("打印机"), 0, 3);
            TableLayoutPanel printerRow = new TableLayoutPanel();
            printerRow.Dock = DockStyle.Fill;
            printerRow.ColumnCount = 2;
            printerRow.RowCount = 1;
            printerRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            printerRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92F));
            printerRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            printerRow.Margin = new Padding(0);
            printerRow.Padding = new Padding(0);
            printerRow.BackColor = Color.White;
            _cmbPrinter = new ComboBox();
            _cmbPrinter.Dock = DockStyle.Fill;
            _cmbPrinter.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbPrinter.Margin = new Padding(0, 5, 8, 5);
            _cmbPrinter.SelectedIndexChanged += new EventHandler(OnPrinterChanged);
            printerRow.Controls.Add(_cmbPrinter, 0, 0);
            _lblPrinterStatus = new Label();
            _lblPrinterStatus.Dock = DockStyle.Fill;
            _lblPrinterStatus.TextAlign = ContentAlignment.MiddleLeft;
            _lblPrinterStatus.ForeColor = GrayText;
            _lblPrinterStatus.Text = "状态：—";
            _lblPrinterStatus.Margin = new Padding(0, 0, 0, 0);
            _lblPrinterStatus.AutoEllipsis = true;
            printerRow.Controls.Add(_lblPrinterStatus, 1, 0);
            SetSettingFieldWidth(printerRow, 600);
            p.Controls.Add(printerRow, 1, 3);
            p.SetColumnSpan(printerRow, 3);

            TableLayoutPanel speedRow = new TableLayoutPanel();
            speedRow.Dock = DockStyle.Fill;
            speedRow.ColumnCount = 5;
            speedRow.RowCount = 1;
            speedRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90F));
            speedRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 216F));
            speedRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 76F));
            speedRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 216F));
            speedRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            speedRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            speedRow.Margin = new Padding(0);
            speedRow.Padding = new Padding(0);
            speedRow.BackColor = Color.White;

            speedRow.Controls.Add(MakeSettingLabel("打印速度"), 0, 0);
            _cmbSpeed = new ComboBox();
            _cmbSpeed.Dock = DockStyle.Fill;
            _cmbSpeed.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbSpeed.Margin = new Padding(0, 5, 8, 5);
            _cmbSpeed.Items.Add(Localization.Translate("默认"));
            for (int i = 2; i <= 12; i++)
            {
                _cmbSpeed.Items.Add(i.ToString(CultureInfo.InvariantCulture) + " ips");
            }
            _cmbSpeed.SelectedIndex = 0;
            _cmbSpeed.Enabled = false;
            _cmbSpeed.SelectedIndexChanged += new EventHandler(OnSpeedChanged);
            speedRow.Controls.Add(_cmbSpeed, 1, 0);

            speedRow.Controls.Add(MakeSettingLabel("打印浓度"), 2, 0);
            _cmbDensity = new ComboBox();
            _cmbDensity.Dock = DockStyle.Fill;
            _cmbDensity.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbDensity.Margin = new Padding(0, 5, 8, 5);
            _cmbDensity.Items.Add(Localization.Translate("默认"));
            for (int i = 0; i <= 30; i++)
            {
                _cmbDensity.Items.Add(i.ToString(CultureInfo.InvariantCulture));
            }
            _cmbDensity.SelectedIndex = 0;
            _cmbDensity.Enabled = false;
            _cmbDensity.SelectedIndexChanged += new EventHandler(OnDensityChanged);
            speedRow.Controls.Add(_cmbDensity, 3, 0);
            p.Controls.Add(speedRow, 0, 4);
            p.SetColumnSpan(speedRow, 4);

            _lblSheet = MakeSettingLabel("工作表");
            p.Controls.Add(_lblSheet, 0, 5);
            _cmbSheet = new ComboBox();
            _cmbSheet.Dock = DockStyle.Fill;
            _cmbSheet.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbSheet.Margin = new Padding(0, 5, 8, 5);
            _cmbSheet.SelectedIndexChanged += new EventHandler(OnSheetSelectionChanged);
            SetSettingFieldWidth(_cmbSheet, 500);
            p.Controls.Add(_cmbSheet, 1, 5);
            p.SetColumnSpan(_cmbSheet, 3);

            _lblDefaultCopies = MakeSettingLabel("默认打印份数");
            p.Controls.Add(_lblDefaultCopies, 0, 6);
            Control batchCtrl = BuildDefaultCopiesControl();
            _defaultCopiesControl = batchCtrl;
            p.Controls.Add(batchCtrl, 1, 6);
            p.SetColumnSpan(batchCtrl, 2);

            p.Controls.Add(MakeSettingLabel("字段映射"), 0, 7);
            Control mapCtrl = BuildMappingControl();
            p.Controls.Add(mapCtrl, 1, 7);
            p.SetColumnSpan(mapCtrl, 2);

            _btnPrint = MakeButton("打印勾选 (0)", true);
            _btnPrint.Dock = DockStyle.None;
            _btnPrint.Anchor = AnchorStyles.None;
            _btnPrint.Margin = new Padding(0);
            _btnPrint.Size = new Size(210, 64);
            _btnPrint.Font = new Font(this.Font.FontFamily, 11F, FontStyle.Bold);
            _btnPrint.Click += new EventHandler(OnPrintClick);
            p.Controls.Add(_btnPrint, 3, 6);
            p.SetColumnSpan(_btnPrint, 2);
            p.SetRowSpan(_btnPrint, 2);

            _btnTestPrint = MakeButton("试打 1 张", false);
            _btnTestPrint.Dock = DockStyle.None;
            _btnTestPrint.Anchor = AnchorStyles.Top | AnchorStyles.Left;
            _btnTestPrint.Margin = new Padding(0);
            _btnTestPrint.Size = new Size(210, 32);
            _btnTestPrint.Click += new EventHandler(OnTestPrintClick);

            return p;
        }

        private TableLayoutPanel BuildPrintOverview()
        {
            TableLayoutPanel p = new TableLayoutPanel();
            p.BackColor = Color.White;
            p.ColumnCount = 2;
            p.RowCount = 4;
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55F));
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45F));
            p.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
            p.RowStyles.Add(new RowStyle(SizeType.Absolute, 1F));
            p.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            p.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            p.Margin = new Padding(0);
            p.Padding = new Padding(0);
            p.Size = new Size(220, 75);

            Label title = new Label();
            title.Text = "打印概览";
            title.Font = new Font(this.Font.FontFamily, 8.5F, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(98, 106, 118);
            title.Dock = DockStyle.Fill;
            title.TextAlign = ContentAlignment.MiddleLeft;
            title.Margin = new Padding(0);
            p.Controls.Add(title, 0, 0);
            _chkFloatPrint = new CheckBox();
            _chkFloatPrint.Text = "悬浮";
            _chkFloatPrint.Appearance = Appearance.Button;
            _chkFloatPrint.FlatStyle = FlatStyle.Flat;
            _chkFloatPrint.FlatAppearance.BorderSize = 1;
            _chkFloatPrint.FlatAppearance.BorderColor = Color.FromArgb(200, 207, 214);
            _chkFloatPrint.TextAlign = ContentAlignment.MiddleCenter;
            _chkFloatPrint.Font = new Font(this.Font.FontFamily, 8F, FontStyle.Regular);
            _chkFloatPrint.ForeColor = Color.FromArgb(60, 70, 82);
            _chkFloatPrint.BackColor = Color.White;
            _chkFloatPrint.Anchor = AnchorStyles.Right;
            _chkFloatPrint.Size = new Size(58, 22);
            _chkFloatPrint.Margin = new Padding(0);
            _chkFloatPrint.TabStop = false;
            _chkFloatPrint.CheckedChanged += new EventHandler(OnFloatPrintCheckedChanged);
            p.Controls.Add(_chkFloatPrint, 1, 0);

            Panel line = new Panel();
            line.BackColor = Color.FromArgb(231, 237, 244);
            line.Dock = DockStyle.Fill;
            line.Margin = new Padding(0, 4, 0, 4);
            p.Controls.Add(line, 0, 1);
            p.SetColumnSpan(line, 2);

            Label rowsCaption = new Label();
            rowsCaption.Text = "选中行数";
            rowsCaption.Font = new Font(this.Font.FontFamily, 9F, FontStyle.Regular);
            rowsCaption.ForeColor = GrayText;
            rowsCaption.Dock = DockStyle.Fill;
            rowsCaption.TextAlign = ContentAlignment.MiddleLeft;
            rowsCaption.Margin = new Padding(0);
            p.Controls.Add(rowsCaption, 0, 2);

            _lblOverviewRows = new Label();
            _lblOverviewRows.Text = "0";
            _lblOverviewRows.Font = new Font(this.Font.FontFamily, 18F, FontStyle.Bold);
            _lblOverviewRows.ForeColor = Accent;
            _lblOverviewRows.Dock = DockStyle.Fill;
            _lblOverviewRows.TextAlign = ContentAlignment.MiddleRight;
            _lblOverviewRows.Margin = new Padding(0);
            _lblOverviewRows.AccessibleName = "打印概览：选中行数";
            p.Controls.Add(_lblOverviewRows, 1, 2);

            Label copiesCaption = new Label();
            copiesCaption.Text = "打印张数";
            copiesCaption.Font = new Font(this.Font.FontFamily, 9F, FontStyle.Regular);
            copiesCaption.ForeColor = GrayText;
            copiesCaption.Dock = DockStyle.Fill;
            copiesCaption.TextAlign = ContentAlignment.MiddleLeft;
            copiesCaption.Margin = new Padding(0);
            p.Controls.Add(copiesCaption, 0, 3);

            _lblOverviewCopies = new Label();
            _lblOverviewCopies.Text = "0";
            _lblOverviewCopies.Font = new Font(this.Font.FontFamily, 18F, FontStyle.Bold);
            _lblOverviewCopies.ForeColor = Accent;
            _lblOverviewCopies.Dock = DockStyle.Fill;
            _lblOverviewCopies.TextAlign = ContentAlignment.MiddleRight;
            _lblOverviewCopies.Margin = new Padding(0);
            _lblOverviewCopies.AccessibleName = "打印概览：打印张数";
            p.Controls.Add(_lblOverviewCopies, 1, 3);

            AttachPrintOverviewDrag(p);
            return p;
        }

        private void PositionPrintOverview()
        {
            if (_floatPrintOn) return;
            if (_settingsHost == null || _settingsPanel == null || _btnPrint == null || _printOverview == null) return;
            if (_settingsHost.IsDisposed || _settingsPanel.IsDisposed || _btnPrint.IsDisposed || _printOverview.IsDisposed) return;
            _settingsPanel.PerformLayout();
            if (_btnTestPrint != null && !_btnTestPrint.IsDisposed && _btnTestPrint.Parent == _settingsHost)
            {
                int testWidth = 210;
                int testX = _settingsPanel.Left + _btnPrint.Left + (_btnPrint.Width - testWidth) / 2;
                int testY = _settingsPanel.Top + _btnPrint.Top + _btnPrint.Height + 6;
                _btnTestPrint.SetBounds(testX, testY, testWidth, 32);
                _btnTestPrint.BringToFront();
            }
            int fieldEnd = _settingsPanel.Padding.Left + 90 + 600;
            int gap = 14;
            int available = _settingsPanel.Width - _settingsPanel.Padding.Right - (fieldEnd + gap);
            if (available < 120)
            {
                _printOverview.Visible = false;
                return;
            }
            int width = Math.Min(220, available);
            int minX = _settingsPanel.Left + fieldEnd + gap;
            int contentRight = _settingsPanel.Left + _settingsPanel.Width - _settingsPanel.Padding.Right;
            int buttonCenter = _settingsPanel.Left + _btnPrint.Left + _btnPrint.Width / 2;
            int x = buttonCenter - width / 2;
            int maxX = contentRight - width;
            if (x < minX) x = minX;
            if (x > maxX) x = maxX;
            int y = _settingsPanel.Top + _btnPrint.Top - _printOverview.Height - 8;
            _printOverview.SetBounds(x, y, width, _printOverview.Height);
            _printOverview.Visible = true;
            _printOverview.BringToFront();
        }

        private void AttachPrintOverviewDrag(Control c)
        {
            if (c == null || c == _chkFloatPrint) return;
            c.MouseDown += new MouseEventHandler(OnFloatingPrintMouseDown);
            foreach (Control child in c.Controls) AttachPrintOverviewDrag(child);
        }

        private void OnFloatingPrintMouseDown(object sender, MouseEventArgs e)
        {
            if (!_floatPrintOn || _floatingPrintForm == null || _floatingPrintForm.IsDisposed) return;
            if (e.Button != MouseButtons.Left) return;
            try
            {
                ReleaseCapture();
                SendMessage(_floatingPrintForm.Handle, 0xA1, (IntPtr)2, IntPtr.Zero);
            }
            catch { }
        }

        private void OnFloatPrintCheckedChanged(object sender, EventArgs e)
        {
            if (_switchingPrintDock) return;
            SetPrintFloating(_chkFloatPrint.Checked);
        }

        private void SetPrintFloating(bool floating)
        {
            if (_settingsPanel == null || _settingsHost == null || _printOverview == null || _btnPrint == null || _btnTestPrint == null || _chkFloatPrint == null) return;
            if (_floatPrintOn == floating) return;
            _switchingPrintDock = true;
            try
            {
                if (floating)
                {
                    _floatPrintOn = true;
                    if (_floatingPrintBounds.IsEmpty || _floatingPrintBounds.Width < 220 || _floatingPrintBounds.Height < 180)
                    {
                        int w = Math.Max(240, _printOverview.Width + 20);
                        int h = 2 + 16 + _printOverview.Height + 64 + 36;
                        Point anchor = _btnPrint.PointToScreen(Point.Empty);
                        Rectangle wa = Screen.FromControl(this).WorkingArea;
                        int x = Math.Min(wa.Right - w - 20, Math.Max(wa.Left + 20, anchor.X - 10));
                        int y = Math.Min(wa.Bottom - h - 20, Math.Max(wa.Top + 20, anchor.Y - _printOverview.Height - 20));
                        _floatingPrintBounds = new Rectangle(x, y, w, h);
                    }
                    _printOverview.Visible = false;
                    _settingsHost.Controls.Remove(_printOverview);
                    _settingsPanel.Controls.Remove(_btnPrint);
                    _settingsHost.Controls.Remove(_btnTestPrint);
                    Form f = new Form();
                    f.Text = "打印勾选";
                    f.FormBorderStyle = FormBorderStyle.None;
                    f.StartPosition = FormStartPosition.Manual;
                    f.ShowInTaskbar = false;
                    f.TopMost = true;
                    f.BackColor = Color.FromArgb(65, 79, 92);
                    f.Padding = new Padding(1);
                    f.Bounds = _floatingPrintBounds;
                    f.KeyPreview = true;
                    f.FormClosing += new FormClosingEventHandler(OnFloatingPrintFormClosing);
                    f.KeyDown += delegate(object s, KeyEventArgs e)
                    {
                        if (e.KeyCode == Keys.Escape && _chkFloatPrint != null)
                        {
                            e.Handled = true;
                            _chkFloatPrint.Checked = false;
                        }
                    };
                    TableLayoutPanel root = new TableLayoutPanel();
                    root.Dock = DockStyle.Fill;
                    root.ColumnCount = 1;
                    root.RowCount = 3;
                    root.Margin = new Padding(0);
                    root.Padding = new Padding(8);
                    root.BackColor = Color.White;
                    root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                    root.RowStyles.Add(new RowStyle(SizeType.Absolute, _printOverview.Height));
                    root.RowStyles.Add(new RowStyle(SizeType.Absolute, 64F));
                    root.RowStyles.Add(new RowStyle(SizeType.Absolute, 36F));
                    root.Controls.Add(_printOverview, 0, 0);
                    root.Controls.Add(_btnPrint, 0, 1);
                    root.Controls.Add(_btnTestPrint, 0, 2);
                    root.SetColumnSpan(_printOverview, 1);
                    root.SetRowSpan(_printOverview, 1);
                    root.SetColumnSpan(_btnPrint, 1);
                    root.SetRowSpan(_btnPrint, 1);
                    root.SetColumnSpan(_btnTestPrint, 1);
                    root.SetRowSpan(_btnTestPrint, 1);
                    _printOverview.Dock = DockStyle.Fill;
                    _printOverview.Margin = new Padding(0);
                    _printOverview.Visible = true;
                    _btnPrint.Dock = DockStyle.Fill;
                    _btnPrint.Margin = new Padding(0);
                    _btnTestPrint.Dock = DockStyle.Fill;
                    _btnTestPrint.Margin = new Padding(0, 4, 0, 0);
                    f.Controls.Add(root);
                    _floatingPrintForm = f;
                    f.Show();
                }
                else
                {
                    Form f = _floatingPrintForm;
                    if (f != null)
                    {
                        _floatingPrintBounds = f.Bounds;
                        f.FormClosing -= new FormClosingEventHandler(OnFloatingPrintFormClosing);
                        if (_printOverview.Parent != null) _printOverview.Parent.Controls.Remove(_printOverview);
                        if (_btnPrint.Parent != null) _btnPrint.Parent.Controls.Remove(_btnPrint);
                        if (_btnTestPrint.Parent != null) _btnTestPrint.Parent.Controls.Remove(_btnTestPrint);
                        f.Hide();
                        f.Dispose();
                        _floatingPrintForm = null;
                    }
                    _floatPrintOn = false;
                    _printOverview.Dock = DockStyle.None;
                    _printOverview.Visible = false;
                    _settingsHost.Controls.Add(_printOverview);
                    _printOverview.BringToFront();
                    _btnPrint.Dock = DockStyle.None;
                    _btnPrint.Anchor = AnchorStyles.None;
                    _btnPrint.Margin = new Padding(0);
                    _btnPrint.Size = new Size(210, 64);
                    _settingsPanel.Controls.Add(_btnPrint, 3, 6);
                    _settingsPanel.SetColumnSpan(_btnPrint, 2);
                    _settingsPanel.SetRowSpan(_btnPrint, 2);
                    _btnTestPrint.Dock = DockStyle.None;
                    _btnTestPrint.Anchor = AnchorStyles.Top | AnchorStyles.Left;
                    _btnTestPrint.Margin = new Padding(0);
                    _btnTestPrint.Size = new Size(210, 32);
                    _settingsHost.Controls.Add(_btnTestPrint);
                    _btnTestPrint.BringToFront();
                    _settingsPanel.PerformLayout();
                    PositionPrintOverview();
                }
            }
            finally
            {
                _switchingPrintDock = false;
                try { if (_chkFloatPrint != null && _chkFloatPrint.Checked != floating) _chkFloatPrint.Checked = floating; } catch { }
            }
        }

        private void OnFloatingPrintFormClosing(object sender, FormClosingEventArgs e)
        {
            if (_switchingPrintDock) return;
            e.Cancel = true;
            if (_chkFloatPrint != null) _chkFloatPrint.Checked = false;
        }

        private void CloseFloatingPrintOnShutdown()
        {
            if (_floatingPrintForm == null) return;
            _switchingPrintDock = true;
            try
            {
                Form f = _floatingPrintForm;
                _floatingPrintForm = null;
                _floatPrintOn = false;
                f.FormClosing -= new FormClosingEventHandler(OnFloatingPrintFormClosing);
                if (_printOverview != null && _printOverview.Parent != null) _printOverview.Parent.Controls.Remove(_printOverview);
                if (_btnPrint != null && _btnPrint.Parent != null) _btnPrint.Parent.Controls.Remove(_btnPrint);
                if (_btnTestPrint != null && _btnTestPrint.Parent != null) _btnTestPrint.Parent.Controls.Remove(_btnTestPrint);
                try { f.Dispose(); } catch { }
            }
            catch { }
            finally { _switchingPrintDock = false; }
        }

        private Label MakeFloatHint(string text)
        {
            Label hint = new Label();
            hint.Text = text;
            hint.Dock = DockStyle.Fill;
            hint.TextAlign = ContentAlignment.MiddleCenter;
            hint.BackColor = Color.FromArgb(238, 241, 245);
            hint.ForeColor = GrayText;
            return hint;
        }

        private void AttachRegionResizeGrip(Form f)
        {
            if (f == null || f.IsDisposed) return;
            Label grip = new Label();
            grip.Text = "◢";
            grip.AutoSize = false;
            grip.Size = new Size(18, 18);
            grip.TextAlign = ContentAlignment.MiddleCenter;
            grip.Font = new Font(this.Font.FontFamily, 8F, FontStyle.Regular);
            grip.ForeColor = GrayText;
            grip.BackColor = Color.White;
            grip.Cursor = Cursors.SizeNWSE;
            grip.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            grip.Location = new Point(f.ClientSize.Width - 18, f.ClientSize.Height - 18);
            grip.MouseDown += delegate(object s, MouseEventArgs e)
            {
                if (e.Button != MouseButtons.Left) return;
                Control ctl = s as Control;
                Form owner = ctl == null ? null : ctl.FindForm();
                if (owner == null || owner.IsDisposed) return;
                try
                {
                    ReleaseCapture();
                    SendMessage(owner.Handle, 0xA1, (IntPtr)17, IntPtr.Zero);
                }
                catch { }
            };
            f.Controls.Add(grip);
            grip.BringToFront();
        }

        private void OnFloatSettingsCheckedChanged(object sender, EventArgs e)
        {
            if (_switchingSettingsDock) return;
            SetSettingsFloating(_chkFloatSettings.Checked);
        }

        private void OnFloatingSettingsMouseDown(object sender, MouseEventArgs e)
        {
            if (!_floatSettingsOn || _floatingSettingsForm == null || _floatingSettingsForm.IsDisposed) return;
            if (e.Button != MouseButtons.Left) return;
            try
            {
                ReleaseCapture();
                SendMessage(_floatingSettingsForm.Handle, 0xA1, (IntPtr)2, IntPtr.Zero);
            }
            catch { }
        }

        private void SetSettingsFloating(bool floating)
        {
            if (_settingsHost == null || _topSplit == null || _chkFloatSettings == null) return;
            if (_floatSettingsOn == floating) return;
            _switchingSettingsDock = true;
            try
            {
                if (floating)
                {
                    if (_floatingSettingsBounds.IsEmpty)
                    {
                        Rectangle wa = Screen.FromControl(this).WorkingArea;
                        int w = Math.Max(900, _settingsHost.Width);
                        int h = Math.Max(560, _settingsHost.Height);
                        if (w > wa.Width - 30) w = Math.Max(700, wa.Width - 30);
                        if (h > wa.Height - 30) h = Math.Max(420, wa.Height - 30);
                        Point p = _settingsHost.PointToScreen(Point.Empty);
                        int x = Math.Min(wa.Right - w - 20, Math.Max(wa.Left + 20, p.X));
                        int y = Math.Min(wa.Bottom - h - 20, Math.Max(wa.Top + 20, p.Y));
                        _floatingSettingsBounds = new Rectangle(x, y, w, h);
                    }
                    _topSplit.Panel1.Controls.Remove(_settingsHost);
                    _settingsFloatHint = MakeFloatHint("数据与打印设置已悬浮\r\n可在悬浮窗标题处拖动，点击“悬浮”恢复停靠");
                    _topSplit.Panel1.Controls.Add(_settingsFloatHint);
                    _settingsFloatHint.BringToFront();
                    FloatingPreviewForm f = new FloatingPreviewForm();
                    f.Text = "数据与打印设置";
                    f.MinimumSize = new Size(760, 360);
                    f.FormBorderStyle = FormBorderStyle.None;
                    f.StartPosition = FormStartPosition.Manual;
                    f.ShowInTaskbar = false;
                    f.TopMost = true;
                    f.BackColor = Color.FromArgb(65, 79, 92);
                    f.Padding = new Padding(1);
                    f.Bounds = _floatingSettingsBounds;
                    f.KeyPreview = true;
                    f.FormClosing += new FormClosingEventHandler(OnFloatingSettingsFormClosing);
                    f.KeyDown += delegate(object s, KeyEventArgs e)
                    {
                        if (e.KeyCode == Keys.Escape && _chkFloatSettings != null)
                        {
                            e.Handled = true;
                            _chkFloatSettings.Checked = false;
                        }
                    };
                    _settingsHost.Dock = DockStyle.Fill;
                    f.Controls.Add(_settingsHost);
                    AttachRegionResizeGrip(f);
                    _floatingSettingsForm = f;
                    _floatSettingsOn = true;
                    f.Show();
                    f.PerformLayout();
                    LayoutSettingsHost(_settingsHost, _settingsPanel);
                    PositionPrintOverview();
                }
                else
                {
                    Form f = _floatingSettingsForm;
                    if (f != null)
                    {
                        _floatingSettingsBounds = f.Bounds;
                        f.FormClosing -= new FormClosingEventHandler(OnFloatingSettingsFormClosing);
                        if (f.Controls.Contains(_settingsHost)) f.Controls.Remove(_settingsHost);
                        f.Hide();
                        f.Dispose();
                        _floatingSettingsForm = null;
                    }
                    _floatSettingsOn = false;
                    if (_settingsFloatHint != null)
                    {
                        if (_settingsFloatHint.Parent != null) _settingsFloatHint.Parent.Controls.Remove(_settingsFloatHint);
                        try { _settingsFloatHint.Dispose(); } catch { }
                        _settingsFloatHint = null;
                    }
                    _settingsHost.Dock = DockStyle.Fill;
                    _topSplit.Panel1.Controls.Add(_settingsHost);
                    _settingsHost.BringToFront();
                    LayoutSettingsHost(_settingsHost, _settingsPanel);
                    PositionPrintOverview();
                }
            }
            finally
            {
                _switchingSettingsDock = false;
                try { if (_chkFloatSettings != null && _chkFloatSettings.Checked != floating) _chkFloatSettings.Checked = floating; } catch { }
            }
        }

        private void OnFloatingSettingsFormClosing(object sender, FormClosingEventArgs e)
        {
            if (_switchingSettingsDock) return;
            e.Cancel = true;
            if (_chkFloatSettings != null) _chkFloatSettings.Checked = false;
        }

        private void CloseFloatingSettingsOnShutdown()
        {
            if (_floatingSettingsForm == null) return;
            _switchingSettingsDock = true;
            try
            {
                Form f = _floatingSettingsForm;
                _floatingSettingsForm = null;
                _floatSettingsOn = false;
                f.FormClosing -= new FormClosingEventHandler(OnFloatingSettingsFormClosing);
                if (f.Controls.Contains(_settingsHost)) f.Controls.Remove(_settingsHost);
                try { f.Dispose(); } catch { }
            }
            catch { }
            finally { _switchingSettingsDock = false; }
        }

        private void OnFloatDataCheckedChanged(object sender, EventArgs e)
        {
            if (_switchingDataDock) return;
            SetDataFloating(_chkFloatData.Checked);
        }

        private void OnFloatingDataMouseDown(object sender, MouseEventArgs e)
        {
            if (!_floatDataOn || _floatingDataForm == null || _floatingDataForm.IsDisposed) return;
            if (e.Button != MouseButtons.Left) return;
            try
            {
                ReleaseCapture();
                SendMessage(_floatingDataForm.Handle, 0xA1, (IntPtr)2, IntPtr.Zero);
            }
            catch { }
        }

        private void SetDataFloating(bool floating)
        {
            if (_lowerArea == null || _mainSplit == null || _chkFloatData == null) return;
            if (_floatDataOn == floating) return;
            _switchingDataDock = true;
            try
            {
                if (floating)
                {
                    if (_floatingDataBounds.IsEmpty)
                    {
                        Rectangle wa = Screen.FromControl(this).WorkingArea;
                        int w = Math.Max(1000, _lowerArea.Width);
                        int h = Math.Max(420, _lowerArea.Height);
                        if (w > wa.Width - 30) w = Math.Max(700, wa.Width - 30);
                        if (h > wa.Height - 30) h = Math.Max(320, wa.Height - 30);
                        Point p = _lowerArea.PointToScreen(Point.Empty);
                        int x = Math.Min(wa.Right - w - 20, Math.Max(wa.Left + 20, p.X));
                        int y = Math.Min(wa.Bottom - h - 20, Math.Max(wa.Top + 20, p.Y));
                        _floatingDataBounds = new Rectangle(x, y, w, h);
                    }
                    _mainSplit.Panel2.Controls.Remove(_lowerArea);
                    _dataFloatHint = MakeFloatHint("下方数据表已悬浮\r\n可在悬浮窗顶部筛选栏处拖动，点击“悬浮”恢复停靠");
                    _mainSplit.Panel2.Controls.Add(_dataFloatHint);
                    _dataFloatHint.BringToFront();
                    FloatingPreviewForm f = new FloatingPreviewForm();
                    f.Text = "数据表与勾选";
                    f.MinimumSize = new Size(600, 260);
                    f.FormBorderStyle = FormBorderStyle.None;
                    f.StartPosition = FormStartPosition.Manual;
                    f.ShowInTaskbar = false;
                    f.TopMost = true;
                    f.BackColor = Color.FromArgb(65, 79, 92);
                    f.Padding = new Padding(1);
                    f.Bounds = _floatingDataBounds;
                    f.KeyPreview = true;
                    f.FormClosing += new FormClosingEventHandler(OnFloatingDataFormClosing);
                    f.KeyDown += delegate(object s, KeyEventArgs e)
                    {
                        if (e.KeyCode == Keys.Escape && _chkFloatData != null)
                        {
                            e.Handled = true;
                            _chkFloatData.Checked = false;
                        }
                    };
                    _lowerArea.Dock = DockStyle.Fill;
                    f.Controls.Add(_lowerArea);
                    AttachRegionResizeGrip(f);
                    _floatingDataForm = f;
                    _floatDataOn = true;
                    f.Show();
                    f.PerformLayout();
                }
                else
                {
                    Form f = _floatingDataForm;
                    if (f != null)
                    {
                        _floatingDataBounds = f.Bounds;
                        f.FormClosing -= new FormClosingEventHandler(OnFloatingDataFormClosing);
                        if (f.Controls.Contains(_lowerArea)) f.Controls.Remove(_lowerArea);
                        f.Hide();
                        f.Dispose();
                        _floatingDataForm = null;
                    }
                    _floatDataOn = false;
                    if (_dataFloatHint != null)
                    {
                        if (_dataFloatHint.Parent != null) _dataFloatHint.Parent.Controls.Remove(_dataFloatHint);
                        try { _dataFloatHint.Dispose(); } catch { }
                        _dataFloatHint = null;
                    }
                    _lowerArea.Dock = DockStyle.Fill;
                    _mainSplit.Panel2.Controls.Add(_lowerArea);
                    _lowerArea.BringToFront();
                    _mainSplit.Panel2.PerformLayout();
                }
            }
            finally
            {
                _switchingDataDock = false;
                try { if (_chkFloatData != null && _chkFloatData.Checked != floating) _chkFloatData.Checked = floating; } catch { }
            }
        }

        private void OnFloatingDataFormClosing(object sender, FormClosingEventArgs e)
        {
            if (_switchingDataDock) return;
            e.Cancel = true;
            if (_chkFloatData != null) _chkFloatData.Checked = false;
        }

        private void CloseFloatingDataOnShutdown()
        {
            if (_floatingDataForm == null) return;
            _switchingDataDock = true;
            try
            {
                Form f = _floatingDataForm;
                _floatingDataForm = null;
                _floatDataOn = false;
                f.FormClosing -= new FormClosingEventHandler(OnFloatingDataFormClosing);
                if (f.Controls.Contains(_lowerArea)) f.Controls.Remove(_lowerArea);
                try { f.Dispose(); } catch { }
            }
            catch { }
            finally { _switchingDataDock = false; }
        }

        private void UpdatePrintOverview()
        {
            if (_lblOverviewRows == null || _lblOverviewCopies == null) return;
            int selected = 0;
            long total = 0;
            bool invalid = false;
            if (_data != null)
            {
                for (int i = 0; i < _data.Rows.Count; i++)
                {
                    RowData row = _data.Rows[i];
                    if (row == null || !row.Checked) continue;
                    selected++;
                    bool usedDefault;
                    string raw;
                    int copies = GetEffectiveCopies(row, out usedDefault, out raw);
                    if (copies > 0) total += (long)copies * GetSerialCount(row);
                    else invalid = true;
                }
            }
            _lblOverviewRows.Text = selected.ToString("N0", CultureInfo.InvariantCulture);
            _lblOverviewCopies.Text = invalid ? "—" : total.ToString("N0", CultureInfo.InvariantCulture);
            _lblOverviewCopies.ForeColor = invalid ? Color.FromArgb(190, 55, 45) : Accent;
            if (_tip != null)
            {
                _tip.SetToolTip(_lblOverviewCopies, invalid
                    ? "有勾选行未填写有效打印份数，将按 1 张打印。"
                    : "当前勾选行的合计打印张数。");
            }
        }

        private static void SetSettingFieldWidth(Control control, int width)
        {
            control.Dock = DockStyle.None;
            control.Anchor = AnchorStyles.Left | AnchorStyles.Top | AnchorStyles.Bottom;
            control.Width = width;
        }

        private Control BuildDataSelector()
        {
            TableLayoutPanel t = new TableLayoutPanel();
            t.Dock = DockStyle.Fill;
            t.ColumnCount = 4;
            t.RowCount = 1;
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 66F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 38F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 38F));
            t.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            t.Margin = new Padding(0);
            t.Padding = new Padding(0);
            t.BackColor = Color.White;

            _lblExcelPath = new Label();
            _lblExcelPath.Dock = DockStyle.Fill;
            _lblExcelPath.AutoEllipsis = true;
            _lblExcelPath.TextAlign = ContentAlignment.MiddleLeft;
            _lblExcelPath.BorderStyle = BorderStyle.FixedSingle;
            _lblExcelPath.BackColor = Color.FromArgb(249, 250, 251);
            _lblExcelPath.ForeColor = Color.FromArgb(90, 96, 105);
            _lblExcelPath.Margin = new Padding(0, 5, 4, 5);
            _lblExcelPath.Padding = new Padding(6, 0, 4, 0);
            _lblExcelPath.Text = string.IsNullOrEmpty(_settings.ExcelPath) ? "未打开 Excel" : _settings.ExcelPath;
            t.Controls.Add(_lblExcelPath, 0, 0);

            _btnOpenExcel = MakeButton("选择…", false);
            _btnOpenExcel.Dock = DockStyle.Fill;
            _btnOpenExcel.Margin = new Padding(0, 5, 4, 5);
            _btnOpenExcel.Click += new EventHandler(OnOpenExcelClick);
            t.Controls.Add(_btnOpenExcel, 1, 0);

            _btnOpenExcelExternal = MakeIconButton(CreateUiIcon(UiIcon.Excel), "打开 Excel 编辑");
            _btnOpenExcelExternal.Dock = DockStyle.Fill;
            _btnOpenExcelExternal.Margin = new Padding(0, 5, 2, 5);
            _btnOpenExcelExternal.Click += new EventHandler(OnOpenExcelExternalClick);
            t.Controls.Add(_btnOpenExcelExternal, 2, 0);

            _btnReloadExcel = MakeButton("↻", false);
            _btnReloadExcel.Dock = DockStyle.Fill;
            _btnReloadExcel.Margin = new Padding(0, 5, 0, 5);
            _btnReloadExcel.Padding = new Padding(0);
            _btnReloadExcel.Font = new Font("Segoe UI Symbol", 11F, FontStyle.Regular, GraphicsUnit.Point);
            _btnReloadExcel.TextAlign = ContentAlignment.MiddleCenter;
            _btnReloadExcel.AccessibleName = "重新读取 Excel";
            _btnReloadExcel.Click += new EventHandler(OnReloadExcelClick);
            t.Controls.Add(_btnReloadExcel, 3, 0);

            return t;
        }

        private Control BuildTemplateSelector()
        {
            TableLayoutPanel t = new TableLayoutPanel();
            t.Dock = DockStyle.Fill;
            t.ColumnCount = 4;
            t.RowCount = 1;
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 66F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 38F));
            // Match the data selector's trailing-button width so the template
            // path box ends at the same x-position as the database box.
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 38F));
            t.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            t.Margin = new Padding(0);
            t.Padding = new Padding(0);
            t.BackColor = Color.White;

            _cmbTemplate = new ComboBox();
            _cmbTemplate.Dock = DockStyle.Fill;
            _cmbTemplate.DropDownStyle = ComboBoxStyle.DropDown;
            _cmbTemplate.Margin = new Padding(0, 6, 4, 6);
            _cmbTemplate.DropDownWidth = 720;
            _cmbTemplate.SelectionChangeCommitted += new EventHandler(OnTemplateSelectionCommitted);
            _cmbTemplate.KeyDown += new KeyEventHandler(OnTemplateKeyDown);
            t.Controls.Add(_cmbTemplate, 0, 0);

            _btnBrowseTemplate = MakeButton("选择…", false);
            _btnBrowseTemplate.Dock = DockStyle.Fill;
            _btnBrowseTemplate.Margin = new Padding(0, 5, 4, 5);
            _btnBrowseTemplate.Click += new EventHandler(OnBrowseTemplateClick);
            t.Controls.Add(_btnBrowseTemplate, 1, 0);

            _btnOpenTemplateExternal = MakeIconButton(CreateUiIcon(UiIcon.Template), "打开模板编辑");
            _btnOpenTemplateExternal.Dock = DockStyle.Fill;
            _btnOpenTemplateExternal.Margin = new Padding(0, 5, 0, 5);
            _btnOpenTemplateExternal.Click += new EventHandler(OnOpenTemplateExternalClick);
            t.Controls.Add(_btnOpenTemplateExternal, 2, 0);

            _btnReloadTemplate = MakeButton("↻", false);
            _btnReloadTemplate.Dock = DockStyle.Fill;
            _btnReloadTemplate.Margin = new Padding(0, 5, 0, 5);
            _btnReloadTemplate.Padding = new Padding(0);
            _btnReloadTemplate.Font = new Font("Segoe UI Symbol", 11F, FontStyle.Regular, GraphicsUnit.Point);
            _btnReloadTemplate.TextAlign = ContentAlignment.MiddleCenter;
            _btnReloadTemplate.AccessibleName = "重新读取模板";
            _btnReloadTemplate.Click += new EventHandler(OnReloadTemplateClick);
            t.Controls.Add(_btnReloadTemplate, 3, 0);

            return t;
        }

        private Control BuildDefaultCopiesControl()
        {
            TableLayoutPanel t = new TableLayoutPanel();
            t.Dock = DockStyle.Fill;
            t.ColumnCount = 3;
            t.RowCount = 1;
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 90F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            t.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            t.Margin = new Padding(0);
            t.Padding = new Padding(0);
            t.BackColor = Color.White;

            _numDefaultCopies = new NumericUpDown();
            _numDefaultCopies.Minimum = 1;
            _numDefaultCopies.Maximum = 9999;
            // The value is intentionally reset to 1 on every launch (not remembered).
            _numDefaultCopies.Value = 1;
            _numDefaultCopies.DecimalPlaces = 0;
            _numDefaultCopies.TextAlign = HorizontalAlignment.Center;
            _numDefaultCopies.Anchor = AnchorStyles.Left | AnchorStyles.Right;
            _numDefaultCopies.Margin = new Padding(0, 6, 6, 5);
            _numDefaultCopies.ValueChanged += new EventHandler(OnDefaultCopiesChanged);
            t.Controls.Add(_numDefaultCopies, 0, 0);

            _btnDefaultCopiesToggle = MakeButton(_defaultCopiesEnabled ? "已启用（点击停用）" : "已停用（点击启用）", false);
            _btnDefaultCopiesToggle.Dock = DockStyle.Fill;
            _btnDefaultCopiesToggle.Margin = new Padding(0, 6, 6, 5);
            _btnDefaultCopiesToggle.Click += new EventHandler(OnDefaultCopiesToggleClick);
            t.Controls.Add(_btnDefaultCopiesToggle, 1, 0);

            _lblDefaultCopiesHint = new Label();
            _lblDefaultCopiesHint.Text = _defaultCopiesEnabled ? "已勾选且为空/无效时使用" : "已停用：空/无效时按 1 张";
            _lblDefaultCopiesHint.Dock = DockStyle.Fill;
            _lblDefaultCopiesHint.AutoEllipsis = true;
            _lblDefaultCopiesHint.TextAlign = ContentAlignment.MiddleLeft;
            _lblDefaultCopiesHint.ForeColor = GrayText;
            _lblDefaultCopiesHint.Margin = new Padding(0, 0, 0, 0);
            t.Controls.Add(_lblDefaultCopiesHint, 2, 0);

            _numDefaultCopies.Enabled = _defaultCopiesEnabled;

            return t;
        }

        private Control BuildMappingControl()
        {
            TableLayoutPanel t = new TableLayoutPanel();
            t.Dock = DockStyle.Fill;
            t.ColumnCount = 4;
            t.RowCount = 1;
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 92F));
            t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            t.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            t.Margin = new Padding(0);
            t.Padding = new Padding(0);
            t.BackColor = Color.White;

            _btnMapping = MakeButton("字段映射…", false);
            _btnMapping.Dock = DockStyle.Fill;
            _btnMapping.Margin = new Padding(0, 5, 8, 5);
            _btnMapping.Click += new EventHandler(OnMappingClick);
            t.Controls.Add(_btnMapping, 0, 0);

            _btnRefreshPreview = MakeButton("刷新预览", false);
            _btnRefreshPreview.Dock = DockStyle.Fill;
            _btnRefreshPreview.Margin = new Padding(0, 5, 8, 5);
            _btnRefreshPreview.Click += new EventHandler(OnRefreshPreviewClick);
            t.Controls.Add(_btnRefreshPreview, 1, 0);

            _btnMappingDetail = MakeButton("查看明细", false);
            _btnMappingDetail.Dock = DockStyle.Fill;
            _btnMappingDetail.Margin = new Padding(0, 5, 8, 5);
            _btnMappingDetail.Click += new EventHandler(OnMappingDetailClick);
            t.Controls.Add(_btnMappingDetail, 2, 0);

            _lblMapping = new Label();
            _lblMapping.Dock = DockStyle.Fill;
            _lblMapping.AutoEllipsis = true;
            _lblMapping.TextAlign = ContentAlignment.MiddleLeft;
            _lblMapping.ForeColor = GrayText;
            _lblMapping.Margin = new Padding(0, 0, 0, 0);
            _lblMapping.Text = "字段映射：未选择模板";
            t.Controls.Add(_lblMapping, 3, 0);

            return t;
        }

        private Control BuildPreviewArea()
        {
            TableLayoutPanel area = new TableLayoutPanel();
            area.Dock = DockStyle.Fill;
            area.ColumnCount = 1;
            area.RowCount = 3;
            area.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            area.RowStyles.Add(new RowStyle(SizeType.Absolute, 30F));
            area.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            area.RowStyles.Add(new RowStyle(SizeType.Absolute, 40F));
            area.Margin = new Padding(0);
            area.Padding = new Padding(10, 8, 10, 6);
            area.BackColor = Color.White;

            TableLayoutPanel headerRow = new TableLayoutPanel();
            headerRow.Dock = DockStyle.Fill;
            headerRow.ColumnCount = 3;
            headerRow.RowCount = 1;
            headerRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110F));
            headerRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            headerRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 66F));
            headerRow.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            headerRow.Margin = new Padding(0);
            headerRow.Padding = new Padding(0);
            headerRow.BackColor = Color.White;
            Label header = new Label();
            header.Text = "标签预览";
            header.Font = new Font(this.Font.FontFamily, 10F, FontStyle.Bold);
            header.ForeColor = Color.FromArgb(40, 47, 57);
            header.Dock = DockStyle.Fill;
            header.TextAlign = ContentAlignment.MiddleLeft;
            header.Margin = new Padding(0);
            headerRow.Controls.Add(header, 0, 0);
            _lblPreviewCopies = new Label();
            _lblPreviewCopies.Dock = DockStyle.Fill;
            _lblPreviewCopies.TextAlign = ContentAlignment.MiddleRight;
            _lblPreviewCopies.ForeColor = GrayText;
            _lblPreviewCopies.AutoEllipsis = true;
            _lblPreviewCopies.Margin = new Padding(0);
            _lblPreviewCopies.Text = "预览：未选择行";
            headerRow.Controls.Add(_lblPreviewCopies, 1, 0);
            _chkFloatPreview = new CheckBox();
            _chkFloatPreview.Text = "悬浮";
            _chkFloatPreview.Appearance = Appearance.Button;
            _chkFloatPreview.FlatStyle = FlatStyle.Flat;
            _chkFloatPreview.FlatAppearance.BorderSize = 1;
            _chkFloatPreview.FlatAppearance.BorderColor = Color.FromArgb(200, 207, 214);
            _chkFloatPreview.TextAlign = ContentAlignment.MiddleCenter;
            _chkFloatPreview.Font = new Font(this.Font.FontFamily, 8.5F, FontStyle.Regular);
            _chkFloatPreview.ForeColor = Color.FromArgb(60, 70, 82);
            _chkFloatPreview.BackColor = Color.White;
            _chkFloatPreview.Dock = DockStyle.Fill;
            _chkFloatPreview.Margin = new Padding(4, 2, 0, 2);
            _chkFloatPreview.TabStop = false;
            _chkFloatPreview.CheckedChanged += new EventHandler(OnFloatPreviewCheckedChanged);
            headerRow.Controls.Add(_chkFloatPreview, 2, 0);
            area.Controls.Add(headerRow, 0, 0);
            AttachPreviewDrag(header);
            AttachPreviewDrag(headerRow);
            AttachPreviewDrag(_lblPreviewCopies);
            AttachPreviewDrag(area);

            _previewPanel = new Panel();
            _previewPanel.Dock = DockStyle.Fill;
            _previewPanel.Margin = new Padding(0);
            _previewPanel.AutoScroll = true;
            _previewPanel.BackColor = Color.FromArgb(238, 241, 245);
            _previewPanel.Resize += new EventHandler(OnPreviewPanelResize);
            AttachPreviewDrag(_previewPanel);
            area.Controls.Add(_previewPanel, 0, 1);

            _picPreview = new PictureBox();
            _picPreview.Visible = false;
            _picPreview.BackColor = Color.White;
            _picPreview.BorderStyle = BorderStyle.FixedSingle;
            _picPreview.SizeMode = PictureBoxSizeMode.Zoom;
            _picPreview.Location = new Point(0, 0);
            _picPreview.Size = new Size(1, 1);
            _picPreview.MouseWheel += new MouseEventHandler(OnPreviewMouseWheel);
            AttachPreviewDrag(_picPreview);
            _previewPanel.Controls.Add(_picPreview);

            _lblPlaceholder = new Label();
            _lblPlaceholder.Dock = DockStyle.Fill;
            _lblPlaceholder.TextAlign = ContentAlignment.MiddleCenter;
            _lblPlaceholder.BackColor = Color.FromArgb(238, 241, 245);
            _lblPlaceholder.ForeColor = Color.FromArgb(120, 128, 138);
            _lblPlaceholder.Text = "选择模板并选中一行数据后，这里显示实时预览";
            _previewPanel.Controls.Add(_lblPlaceholder);
            _lblPlaceholder.BringToFront();
            AttachPreviewDrag(_lblPlaceholder);

            FlowLayoutPanel zoomBar = new FlowLayoutPanel();
            zoomBar.Dock = DockStyle.Fill;
            zoomBar.FlowDirection = FlowDirection.LeftToRight;
            zoomBar.WrapContents = false;
            zoomBar.Margin = new Padding(0);
            zoomBar.Padding = new Padding(0, 5, 0, 3);
            zoomBar.BackColor = Color.White;
            AttachPreviewDrag(zoomBar);
            area.Controls.Add(zoomBar, 0, 2);

            _btnZoomOut = MakeIconButton(CreateUiIcon(UiIcon.ZoomOut), "缩小预览");
            _btnZoomOut.Size = new Size(30, 30);
            _btnZoomOut.Margin = new Padding(0, 0, 4, 0);
            _btnZoomOut.Click += new EventHandler(OnZoomOutClick);
            zoomBar.Controls.Add(_btnZoomOut);

            _btnZoomIn = MakeIconButton(CreateUiIcon(UiIcon.ZoomIn), "放大预览");
            _btnZoomIn.Size = new Size(30, 30);
            _btnZoomIn.Margin = new Padding(0, 0, 8, 0);
            _btnZoomIn.Click += new EventHandler(OnZoomInClick);
            zoomBar.Controls.Add(_btnZoomIn);

            _btnZoomFit = MakeButton("适应", false);
            _btnZoomFit.Size = new Size(62, 30);
            _btnZoomFit.Margin = new Padding(0, 0, 8, 0);
            _btnZoomFit.Click += new EventHandler(OnZoomFitClick);
            zoomBar.Controls.Add(_btnZoomFit);
            _btnZoomAspect = MakeButton("适应标签比例", false);
            _btnZoomAspect.Size = new Size(108, 30);
            _btnZoomAspect.Margin = new Padding(0, 0, 8, 0);
            _btnZoomAspect.Visible = false;
            _btnZoomAspect.Enabled = false;
            _btnZoomAspect.Click += new EventHandler(OnZoomAspectClick);
            zoomBar.Controls.Add(_btnZoomAspect);

            return area;
        }

        private void AttachPreviewDrag(Control c)
        {
            if (c == null) return;
            c.MouseDown += new MouseEventHandler(OnFloatingPreviewMouseDown);
        }

        private void OnFloatingPreviewMouseDown(object sender, MouseEventArgs e)
        {
            if (!_floatPreviewOn || _floatingPreviewForm == null || _floatingPreviewForm.IsDisposed) return;
            if (e.Button != MouseButtons.Left) return;
            try
            {
                ReleaseCapture();
                SendMessage(_floatingPreviewForm.Handle, 0xA1, (IntPtr)2, IntPtr.Zero);
            }
            catch { }
        }

        private void OnFloatingPreviewGripMouseDown(object sender, MouseEventArgs e)
        {
            if (!_floatPreviewOn || _floatingPreviewForm == null || _floatingPreviewForm.IsDisposed) return;
            if (e.Button != MouseButtons.Left) return;
            try
            {
                ReleaseCapture();
                SendMessage(_floatingPreviewForm.Handle, 0xA1, (IntPtr)17, IntPtr.Zero);
            }
            catch { }
        }

        private void OnFloatPreviewCheckedChanged(object sender, EventArgs e)
        {
            if (_switchingPreviewDock) return;
            SetPreviewFloating(_chkFloatPreview.Checked);
        }

        private void SetPreviewFloating(bool floating)
        {
            if (_previewArea == null || _previewDock == null || _chkFloatPreview == null) return;
            if (_floatPreviewOn == floating) return;
            _switchingPreviewDock = true;
            try
            {
                if (floating)
                {
                    _previewDock.Controls.Remove(_previewArea);
                    if (_floatingPreviewBounds.IsEmpty || _floatingPreviewBounds.Width < 360 || _floatingPreviewBounds.Height < 260)
                    {
                        int w = Math.Max(420, Math.Min(900, _previewDock.Width > 0 ? _previewDock.Width : 480));
                        int h = Math.Max(320, Math.Min(680, _previewDock.Height > 0 ? _previewDock.Height : 430));
                        Rectangle wa = Screen.FromControl(this).WorkingArea;
                        int sx = this.PointToScreen(new Point(this.ClientSize.Width - w - 30, 70)).X;
                        int x = Math.Min(wa.Right - w - 20, Math.Max(wa.Left + 20, sx));
                        int y = Math.Min(wa.Bottom - h - 20, Math.Max(wa.Top + 20, wa.Top + 70));
                        _floatingPreviewBounds = new Rectangle(x, y, w, h);
                    }
                    FloatingPreviewForm f = new FloatingPreviewForm();
                    f.Text = "标签预览";
                    f.MinimumSize = new Size(360, 260);
                    f.FormBorderStyle = FormBorderStyle.None;
                    f.StartPosition = FormStartPosition.Manual;
                    f.ShowInTaskbar = false;
                    f.TopMost = true;
                    f.BackColor = Color.FromArgb(65, 79, 92);
                    f.Padding = new Padding(1);
                    f.Bounds = _floatingPreviewBounds;
                    f.KeyPreview = true;
                    f.FormClosing += new FormClosingEventHandler(OnFloatingPreviewFormClosing);
                    f.KeyDown += delegate(object s, KeyEventArgs e)
                    {
                        if (e.KeyCode == Keys.Escape && _chkFloatPreview != null)
                        {
                            e.Handled = true;
                            _chkFloatPreview.Checked = false;
                        }
                    };
                    _previewArea.Dock = DockStyle.Fill;
                    _previewArea.Margin = new Padding(0);
                    f.Controls.Add(_previewArea);
                    Label grip = new Label();
                    grip.Text = "◢";
                    grip.AutoSize = false;
                    grip.Size = new Size(18, 18);
                    grip.TextAlign = ContentAlignment.MiddleCenter;
                    grip.Font = new Font(this.Font.FontFamily, 8F, FontStyle.Regular);
                    grip.ForeColor = GrayText;
                    grip.BackColor = Color.White;
                    grip.Cursor = Cursors.SizeNWSE;
                    grip.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
                    grip.Location = new Point(f.ClientSize.Width - 18, f.ClientSize.Height - 18);
                    grip.MouseDown += new MouseEventHandler(OnFloatingPreviewGripMouseDown);
                    f.Controls.Add(grip);
                    grip.BringToFront();
                    Label hint = new Label();
                    hint.Name = "PreviewFloatHint";
                    hint.Text = "标签预览已悬浮\r\n可在悬浮窗中拖动预览，点击“悬浮”恢复停靠";
                    hint.Dock = DockStyle.Fill;
                    hint.TextAlign = ContentAlignment.MiddleCenter;
                    hint.BackColor = Color.FromArgb(238, 241, 245);
                    hint.ForeColor = GrayText;
                    _previewDock.Controls.Add(hint);
                    _floatingPreviewForm = f;
                    _dockPreviewSplitter = _topSplit.SplitterDistance;
                    _floatPreviewOn = true;
                    f.Show();
                }
                else
                {
                    Form f = _floatingPreviewForm;
                    if (f != null)
                    {
                        _floatingPreviewBounds = f.Bounds;
                        f.FormClosing -= new FormClosingEventHandler(OnFloatingPreviewFormClosing);
                        if (f.Controls.Contains(_previewArea)) f.Controls.Remove(_previewArea);
                        f.Hide();
                        f.Dispose();
                        _floatingPreviewForm = null;
                    }
                    _floatPreviewOn = false;
                    if (_zoomMode == "Aspect")
                    {
                        _zoomMode = "Fit";
                        _settings.ZoomMode = "Fit";
                        SaveSettings();
                    }
                    while (_previewDock.Controls.Count > 0)
                    {
                        Control old = _previewDock.Controls[0];
                        _previewDock.Controls.RemoveAt(0);
                        try { old.Dispose(); } catch { }
                    }
                    _previewDock.Controls.Add(_previewArea);
                    _previewArea.Dock = DockStyle.Fill;
                    _previewArea.Visible = true;
                    if (_previewImage != null) ApplyZoom();
                }
            }
            finally
            {
                _switchingPreviewDock = false;
                try { if (_chkFloatPreview != null && _chkFloatPreview.Checked != floating) _chkFloatPreview.Checked = floating; } catch { }
            }
            UpdateZoomAspectButton();
        }

        private void OnFloatingPreviewFormClosing(object sender, FormClosingEventArgs e)
        {
            if (_switchingPreviewDock) return;
            e.Cancel = true;
            if (_chkFloatPreview != null) _chkFloatPreview.Checked = false;
        }

        private void CloseFloatingPreviewOnShutdown()
        {
            if (_floatingPreviewForm == null) return;
            _switchingPreviewDock = true;
            try
            {
                Form f = _floatingPreviewForm;
                _floatingPreviewForm = null;
                _floatPreviewOn = false;
                f.FormClosing -= new FormClosingEventHandler(OnFloatingPreviewFormClosing);
                if (f.Controls.Contains(_previewArea)) f.Controls.Remove(_previewArea);
                try { f.Dispose(); } catch { }
            }
            catch { }
            finally { _switchingPreviewDock = false; }
        }

        private Control BuildFilterBar()
        {
            TableLayoutPanel bar = new TableLayoutPanel();
            bar.Dock = DockStyle.Fill;
            bar.ColumnCount = 9;
            bar.RowCount = 1;
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 310F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 142F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 64F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 118F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 44F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 100F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 64F));
            bar.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            bar.Margin = new Padding(0);
            bar.Padding = new Padding(4, 0, 4, 0);
            bar.BackColor = Color.White;

            _txtSearch = new TextBox();
            _txtSearch.Dock = DockStyle.Fill;
            _txtSearch.Margin = new Padding(0, 8, 8, 8);
            _txtSearch.BorderStyle = BorderStyle.FixedSingle;
            _txtSearch.TextChanged += new EventHandler(OnSearchTextChanged);
            _txtSearch.HandleCreated += delegate
            {
                try { SendMessage(_txtSearch.Handle, 0x1501, (IntPtr)1, "搜索所有列（空格分隔多个关键词）"); } catch { }
            };
            bar.Controls.Add(_txtSearch, 0, 0);

            _cmbSearchColumn = new ComboBox();
            _cmbSearchColumn.Dock = DockStyle.Fill;
            _cmbSearchColumn.DropDownStyle = ComboBoxStyle.DropDownList;
            _cmbSearchColumn.Margin = new Padding(0, 8, 8, 8);
            _cmbSearchColumn.Items.Add(Localization.Translate("全部列"));
            _cmbSearchColumn.SelectedIndex = 0;
            _cmbSearchColumn.SelectedIndexChanged += new EventHandler(OnSearchColumnChanged);
            bar.Controls.Add(_cmbSearchColumn, 1, 0);

            _btnClearSearch = MakeButton("清除", false);
            _btnClearSearch.Dock = DockStyle.Fill;
            _btnClearSearch.Margin = new Padding(0, 7, 8, 8);
            _btnClearSearch.Click += new EventHandler(OnClearSearch);
            bar.Controls.Add(_btnClearSearch, 2, 0);

            _lblCount = MakeLabel("已选 0 行 · 未加载数据");
            _lblCount.Dock = DockStyle.Fill;
            _lblCount.TextAlign = ContentAlignment.MiddleRight;
            _lblCount.ForeColor = GrayText;
            _lblCount.Margin = new Padding(0, 0, 8, 0);
            bar.Controls.Add(_lblCount, 6, 0);

            _btnSelectAll = MakeButton("全选当前结果", false);
            _btnSelectAll.Dock = DockStyle.Fill;
            _btnSelectAll.Margin = new Padding(0, 7, 8, 8);
            _btnSelectAll.Click += new EventHandler(OnSelectAllClick);
            bar.Controls.Add(_btnSelectAll, 3, 0);

            _btnSelectNone = MakeButton("取消全选", false);
            _btnSelectNone.Dock = DockStyle.Fill;
            _btnSelectNone.Margin = new Padding(0, 7, 8, 8);
            _btnSelectNone.Click += new EventHandler(OnSelectNoneClick);
            bar.Controls.Add(_btnSelectNone, 4, 0);

            _btnSettings = MakeIconButton(CreateUiIcon(UiIcon.Settings), "设置");
            _btnSettings.Dock = DockStyle.Fill;
            _btnSettings.Margin = new Padding(0, 8, 6, 8);
            _btnSettings.Click += new EventHandler(OnSettingsClick);
            bar.Controls.Add(_btnSettings, 5, 0);
            _tip.SetToolTip(_btnSettings, "设置：勾选模式、弹窗设置、默认打印份数显示。");

            _btnColumns = MakeButton("列设置…", false);
            _btnColumns.Dock = DockStyle.Fill;
            _btnColumns.Margin = new Padding(8, 7, 4, 8);
            _btnColumns.Click += new EventHandler(OnColumnSettingsClick);
            bar.Controls.Add(_btnColumns, 7, 0);

            _chkFloatData = new CheckBox();
            _chkFloatData.Text = "悬浮";
            _chkFloatData.Appearance = Appearance.Button;
            _chkFloatData.FlatStyle = FlatStyle.Flat;
            _chkFloatData.FlatAppearance.BorderSize = 1;
            _chkFloatData.FlatAppearance.BorderColor = Color.FromArgb(200, 207, 214);
            _chkFloatData.TextAlign = ContentAlignment.MiddleCenter;
            _chkFloatData.Font = new Font(this.Font.FontFamily, 8.5F, FontStyle.Regular);
            _chkFloatData.ForeColor = Color.FromArgb(60, 70, 82);
            _chkFloatData.BackColor = Color.White;
            _chkFloatData.Dock = DockStyle.Fill;
            _chkFloatData.Margin = new Padding(4, 7, 0, 8);
            _chkFloatData.TabStop = false;
            _chkFloatData.CheckedChanged += new EventHandler(OnFloatDataCheckedChanged);
            bar.Controls.Add(_chkFloatData, 8, 0);
            bar.MouseDown += new MouseEventHandler(OnFloatingDataMouseDown);
            _lblCount.MouseDown += new MouseEventHandler(OnFloatingDataMouseDown);

            return bar;
        }

        private Control BuildBottomBar()
        {
            TableLayoutPanel bar = new TableLayoutPanel();
            bar.Dock = DockStyle.Fill;
            bar.ColumnCount = 5;
            bar.RowCount = 1;
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 140F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 84F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 160F));
            bar.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 104F));
            bar.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            bar.Margin = new Padding(0);
            bar.Padding = new Padding(0);
            bar.BackColor = Color.White;

            _statusLabel = new Label();
            _statusLabel.Dock = DockStyle.Fill;
            _statusLabel.AutoEllipsis = true;
            _statusLabel.TextAlign = ContentAlignment.MiddleLeft;
            _statusLabel.ForeColor = GrayText;
            _statusLabel.Margin = new Padding(12, 8, 8, 8);
            _statusLabel.Text = "就绪 · 表格中的数据可直接修改（仅本次有效，不写入 Excel）";
            bar.Controls.Add(_statusLabel, 0, 0);

            _progress = new ProgressBar();
            _progress.Visible = false;
            _progress.Style = ProgressBarStyle.Marquee;
            _progress.Dock = DockStyle.Fill;
            _progress.Margin = new Padding(4, 22, 10, 22);
            bar.Controls.Add(_progress, 1, 0);

            _btnStopPrint = MakeButton("停止", false);
            _btnStopPrint.Dock = DockStyle.Fill;
            _btnStopPrint.Margin = new Padding(0, 10, 8, 10);
            _btnStopPrint.Visible = false;
            _btnStopPrint.Enabled = false;
            _btnStopPrint.ForeColor = Color.FromArgb(160, 45, 35);
            _btnStopPrint.Click += new EventHandler(OnStopPrintClick);
            bar.Controls.Add(_btnStopPrint, 2, 0);

            _btnActivate = MakeButton("激活", false);
            _btnActivate.Dock = DockStyle.Fill;
            _btnActivate.Margin = new Padding(0, 10, 8, 10);
            _btnActivate.Click += new EventHandler(OnActivateClick);
            bar.Controls.Add(_btnActivate, 3, 0);

            _btnHelp = MakeButton("帮助说明", false);
            _btnHelp.Dock = DockStyle.Fill;
            _btnHelp.Margin = new Padding(0, 10, 12, 10);
            _btnHelp.Click += new EventHandler(OnHelpClick);
            bar.Controls.Add(_btnHelp, 4, 0);

            return bar;
        }

        private Button MakeIconButton(Image image, string accessibleName)
        {
            Button b = MakeButton("", false);
            b.Image = image;
            b.ImageAlign = ContentAlignment.MiddleCenter;
            b.TextAlign = ContentAlignment.MiddleCenter;
            b.Padding = new Padding(0);
            b.Size = new Size(30, 30);
            b.TabStop = false;
            b.AccessibleName = accessibleName;
            if (_tip != null) _tip.SetToolTip(b, accessibleName);
            return b;
        }

        private enum UiIcon
        {
            Excel,
            Template,
            Settings,
            ZoomIn,
            ZoomOut
        }

        private static Bitmap CreateUiIcon(UiIcon kind)
        {
            Bitmap bmp = new Bitmap(20, 20);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);
                if (kind == UiIcon.Excel)
                {
                    using (GraphicsPath path = RoundedRect(new RectangleF(1F, 1F, 18F, 18F), 3F))
                    using (SolidBrush fill = new SolidBrush(Color.FromArgb(32, 145, 80)))
                    {
                        g.FillPath(fill, path);
                    }
                    using (Font font = new Font("Arial", 11F, FontStyle.Bold, GraphicsUnit.Pixel))
                    using (StringFormat sf = new StringFormat())
                    {
                        sf.Alignment = StringAlignment.Center;
                        sf.LineAlignment = StringAlignment.Center;
                        g.DrawString("X", font, Brushes.White, new RectangleF(1F, 1F, 18F, 18F), sf);
                    }
                }
                else if (kind == UiIcon.Template)
                {
                    using (SolidBrush white = new SolidBrush(Color.White))
                    {
                        g.FillRectangle(white, 4F, 2F, 12F, 16F);
                    }
                    using (Pen border = new Pen(Color.FromArgb(0, 112, 204), 1.4F))
                    {
                        g.DrawRectangle(border, 4F, 2F, 12F, 16F);
                    }
                    using (Pen bars = new Pen(Color.FromArgb(40, 47, 57), 1.1F))
                    {
                        g.DrawLine(bars, 6.5F, 6F, 6.5F, 11F);
                        g.DrawLine(bars, 8.5F, 5F, 8.5F, 12F);
                        g.DrawLine(bars, 10.5F, 6F, 10.5F, 11F);
                        g.DrawLine(bars, 12.5F, 5F, 12.5F, 12F);
                    }
                    using (Pen lines = new Pen(Color.FromArgb(130, 140, 155), 1F))
                    {
                        g.DrawLine(lines, 6F, 14F, 14F, 14F);
                        g.DrawLine(lines, 6F, 16F, 11F, 16F);
                    }
                }
                else if (kind == UiIcon.Settings)
                {
                    PointF[] teeth = new PointF[16];
                    for (int i = 0; i < teeth.Length; i++)
                    {
                        float angle = -(float)(Math.PI / 2.0) + (float)(Math.PI * 2.0 * i / teeth.Length);
                        float radius = (i % 2 == 0) ? 8.4F : 6.3F;
                        teeth[i] = new PointF(
                            10F + radius * (float)Math.Cos(angle),
                            10F + radius * (float)Math.Sin(angle));
                    }
                    using (GraphicsPath gear = new GraphicsPath())
                    using (SolidBrush fill = new SolidBrush(Color.FromArgb(64, 73, 86)))
                    {
                        gear.FillMode = FillMode.Alternate;
                        gear.AddPolygon(teeth);
                        gear.AddEllipse(6.6F, 6.6F, 6.8F, 6.8F);
                        g.FillPath(fill, gear);
                    }
                }
                else
                {
                    using (Pen pen = new Pen(Color.FromArgb(45, 52, 62), 1.7F))
                    {
                        pen.StartCap = LineCap.Round;
                        pen.EndCap = LineCap.Round;
                        g.DrawEllipse(pen, 2.5F, 2.5F, 10F, 10F);
                        g.DrawLine(pen, 11.5F, 11.5F, 17.5F, 17.5F);
                        g.DrawLine(pen, 5.8F, 7.5F, 9.2F, 7.5F);
                        if (kind == UiIcon.ZoomIn)
                        {
                            g.DrawLine(pen, 7.5F, 5.8F, 7.5F, 9.2F);
                        }
                    }
                }
            }
            return bmp;
        }

        private static GraphicsPath RoundedRect(RectangleF bounds, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            float d = radius * 2F;
            path.AddArc(bounds.X, bounds.Y, d, d, 180F, 90F);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270F, 90F);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0F, 90F);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90F, 90F);
            path.CloseFigure();
            return path;
        }

        private void LoadWindowBounds()
        {
            try
            {
                if (string.IsNullOrEmpty(_settings.WindowBounds)) return;
                string[] p = _settings.WindowBounds.Split(',');
                if (p.Length != 4) return;
                int l, t, w, h;
                if (!int.TryParse(p[0], out l) || !int.TryParse(p[1], out t) ||
                    !int.TryParse(p[2], out w) || !int.TryParse(p[3], out h)) return;
                if (w < 800 || h < 500) return;
                Rectangle r = new Rectangle(l, t, w, h);
                bool ok = false;
                foreach (Screen s in Screen.AllScreens)
                {
                    Rectangle inter = Rectangle.Intersect(s.WorkingArea, r);
                    if (inter.Width >= 200 && inter.Height >= 200) { ok = true; break; }
                }
                if (!ok) return;
                this.StartPosition = FormStartPosition.Manual;
                this.Bounds = r;
            }
            catch { }
        }

        // ============================================================
        // initial population
        // ============================================================

        private void PopulatePrinters()
        {
            _suppressEvents = true;
            try
            {
                _cmbPrinter.BeginUpdate();
                _cmbPrinter.Items.Clear();
                foreach (string p in PrinterSettings.InstalledPrinters)
                {
                    _cmbPrinter.Items.Add(p);
                }
                _cmbPrinter.EndUpdate();

                string wanted = _settings.PrinterName;
                int idx = string.IsNullOrEmpty(wanted) ? -1 : _cmbPrinter.Items.IndexOf(wanted);
                if (idx < 0)
                {
                    try
                    {
                        PrinterSettings ps = new PrinterSettings();
                        string def = ps.PrinterName;
                        if (!string.IsNullOrEmpty(def))
                        {
                            idx = _cmbPrinter.Items.IndexOf(def);
                        }
                    }
                    catch { }
                }
                if (idx < 0 && _cmbPrinter.Items.Count > 0) idx = 0;
                _cmbPrinter.SelectedIndex = idx;
                if (idx >= 0)
                {
                    _settings.PrinterName = _cmbPrinter.SelectedItem.ToString();
                }
            }
            catch (Exception ex)
            {
                AppPaths.Log("读取打印机列表失败: " + ex.Message);
            }
            finally
            {
                _suppressEvents = false;
            }
        }

        private void PopulateTemplateCombo()
        {
            _suppressEvents = true;
            try
            {
                _cmbTemplate.Items.Clear();
                foreach (string p in _settings.RecentTemplates)
                {
                    if (!string.IsNullOrEmpty(p)) _cmbTemplate.Items.Add(p);
                }
                if (!string.IsNullOrEmpty(_settings.TemplatePath))
                {
                    if (!_cmbTemplate.Items.Contains(_settings.TemplatePath)) _cmbTemplate.Items.Add(_settings.TemplatePath);
                    _cmbTemplate.Text = _settings.TemplatePath;
                    try
                    {
                        _cmbTemplate.SelectionStart = _cmbTemplate.Text.Length;
                        _cmbTemplate.SelectionLength = 0;
                    }
                    catch { }
                    _templatePath = File.Exists(_settings.TemplatePath) ? _settings.TemplatePath : "";
                }
            }
            finally
            {
                _suppressEvents = false;
            }
            _lblExcelPath.Text = string.IsNullOrEmpty(_settings.ExcelPath) ? "未打开 Excel" : _settings.ExcelPath;
            _tip.SetToolTip(_lblExcelPath, _lblExcelPath.Text);
        }

        private string ZoomLabelForMode(string mode)
        {
            if (mode == "Fit") return "适应窗口";
            if (mode == "Aspect") return "适应标签比例";
            double d;
            if (double.TryParse(mode, NumberStyles.Float, CultureInfo.InvariantCulture, out d))
            {
                return (d * 100.0).ToString("0", CultureInfo.InvariantCulture) + "%";
            }
            return "适应窗口";
        }

        private bool IsZoomMode(string mode)
        {
            return mode == "Fit" || mode == "Aspect" || mode == "0.5" || mode == "0.75" || mode == "1" || mode == "1.25" ||
                   mode == "1.5" || mode == "2" || mode == "2.5" || mode == "3";
        }

        private void OnShownForm(object sender, EventArgs e)
        {
            if (_shown) return;
            _shown = true;
            InitSplitSizes();
            _uiTimer.Start();
            RefreshPrinterDefaultsAsync();
            RefreshPrinterStatusAsync();

            if (!string.IsNullOrEmpty(_settings.TemplatePath) && File.Exists(_settings.TemplatePath))
            {
                OpenTemplateAsync(_settings.TemplatePath);
            }
            if (!string.IsNullOrEmpty(_settings.ExcelPath) && File.Exists(_settings.ExcelPath))
            {
                // Starting the program is treated as a fresh import for column order;
                // the original Excel header order is always restored.
                LoadExcelAsync(_settings.ExcelPath, _settings.SheetName, true, true);
            }
            BeginInvoke((MethodInvoker)delegate
            {
                if (_txtSearch != null && !_txtSearch.IsDisposed)
                {
                    _txtSearch.Focus();
                }
                if (_settingsHost != null && !_settingsHost.IsDisposed)
                {
                    _settingsHost.AutoScrollPosition = new Point(0, 0);
                    PositionPrintOverview();
                }
            });
        }

        private void OnFormKeyDown(object sender, KeyEventArgs e)
        {
            if (e.Control && e.KeyCode == Keys.F)
            {
                _txtSearch.Focus();
                _txtSearch.SelectAll();
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.F5)
            {
                if (!string.IsNullOrEmpty(_templatePath)) OpenTemplateAsync(_templatePath);
                e.Handled = true;
            }
        }

        private void OnFormResize(object sender, EventArgs e)
        {
            if (_zoomMode == "Fit" || _zoomMode == "Aspect") ApplyZoom();
        }

        private void InitSplitSizes()
        {
            if (_mainSplit != null && _mainSplit.Height > 0)
            {
                _mainSplit.Panel1MinSize = 220;
                _mainSplit.Panel2MinSize = 220;
                int top = _settings.MainSplitHeight > 0 ? _settings.MainSplitHeight : 340;
                int maxTop = _mainSplit.Height - _mainSplit.Panel2MinSize - _mainSplit.SplitterWidth;
                if (top > maxTop) top = maxTop;
                if (top < _mainSplit.Panel1MinSize) top = _mainSplit.Panel1MinSize;
                if (top > 0) _mainSplit.SplitterDistance = top;
            }
            if (_topSplit != null && _topSplit.Width > 0)
            {
                _topSplit.Panel1MinSize = 920;
                _topSplit.Panel2MinSize = 300;
                int left;
                if (_settings.TopSplitWidth > 0)
                {
                    left = _settings.TopSplitWidth;
                }
                else
                {
                    left = (int)Math.Round(_topSplit.Width * 0.45);
                    if (left > 945) left = 945;
                }
                int maxLeft = _topSplit.Width - _topSplit.Panel2MinSize - _topSplit.SplitterWidth;
                if (left > maxLeft) left = maxLeft;
                if (left < _topSplit.Panel1MinSize) left = _topSplit.Panel1MinSize;
                if (left > 0) _topSplit.SplitterDistance = left;
            }
        }

        private void OnUiTimerTick(object sender, EventArgs e)
        {
            // heartbeat placeholder; kept for future status refreshes
        }

        private void RefreshPrinterStatusAsync()
        {
            if (_cmbPrinter == null || _lblPrinterStatus == null) return;
            int version = ++_printerStatusVersion;
            string printer = _cmbPrinter.SelectedItem == null ? "" : _cmbPrinter.SelectedItem.ToString();
            if (string.IsNullOrEmpty(printer))
            {
                _lblPrinterStatus.Text = "状态：—";
                _lblPrinterStatus.ForeColor = GrayText;
                return;
            }
            _lblPrinterStatus.Text = "状态：检测中…";
            _lblPrinterStatus.ForeColor = GrayText;
            BackgroundWorker w = new BackgroundWorker();
            w.DoWork += delegate(object s, DoWorkEventArgs e)
            {
                e.Result = PrinterStatusService.Query(printer);
            };
            w.RunWorkerCompleted += delegate(object s, RunWorkerCompletedEventArgs e)
            {
                if (version != _printerStatusVersion || this.IsDisposed) return;
                PrinterStatusInfo info = e.Result as PrinterStatusInfo;
                if (info == null)
                {
                    _lblPrinterStatus.Text = "状态：无法读取";
                    _lblPrinterStatus.ForeColor = Color.FromArgb(190, 55, 45);
                    _tip.SetToolTip(_lblPrinterStatus, "无法读取打印机状态。");
                    return;
                }
                _lblPrinterStatus.Text = "状态：" + info.Display;
                _lblPrinterStatus.ForeColor = info.DisplayColor;
                string tip = string.IsNullOrEmpty(info.Detail) ? ("打印机：" + printer) : ("打印机：" + printer + "\r\n" + info.Detail);
                if (info.QueryFailed && !string.IsNullOrEmpty(info.QueryError)) tip += "\r\n" + info.QueryError;
                _tip.SetToolTip(_lblPrinterStatus, tip);
            };
            w.RunWorkerAsync();
        }

        // ============================================================
        // activation
        // ============================================================

        private void UpdateActivationUi()
        {
            bool ok = _license != null && _license.Valid;
            if (ok)
            {
                string t = _license.Expiry.HasValue
                    ? "已激活至 " + _license.Expiry.Value.ToString("yyyy-MM-dd")
                    : "已激活永久";
                _btnActivate.Text = t;
                _tip.SetToolTip(_btnActivate, t + "。点击查看本机机器码和激活状态。");
                _btnActivate.BackColor = Color.White;
                _btnActivate.ForeColor = Color.FromArgb(162, 170, 181);
                _btnActivate.FlatAppearance.BorderSize = 0;
                _btnActivate.FlatAppearance.BorderColor = Color.White;
                _btnActivate.FlatAppearance.MouseOverBackColor = Color.White;
                _btnActivate.FlatAppearance.MouseDownBackColor = Color.White;
                _btnActivate.Cursor = Cursors.Hand;
            }
            else
            {
                TrialStatus trial = TrialService.GetStatus();
                bool trialActive = trial != null && trial.TrialActive;
                _btnActivate.Text = trialActive ? "试用至 " + trial.LastTrialDay.ToString("yyyy-MM-dd") : "激活";
                _tip.SetToolTip(_btnActivate, trialActive
                    ? "试用期内可直接打印；点击可查看本机机器码并输入激活码。"
                    : "点击查看本机机器码并输入激活码。");
                _btnActivate.BackColor = Color.White;
                _btnActivate.ForeColor = trialActive ? Color.FromArgb(166, 102, 34) : Color.FromArgb(190, 70, 40);
                _btnActivate.FlatAppearance.BorderSize = 1;
                _btnActivate.FlatAppearance.BorderColor = trialActive ? Color.FromArgb(230, 214, 184) : Color.FromArgb(230, 190, 176);
                _btnActivate.FlatAppearance.MouseOverBackColor = trialActive ? Color.FromArgb(255, 249, 237) : Color.FromArgb(252, 240, 235);
                _btnActivate.FlatAppearance.MouseDownBackColor = trialActive ? Color.FromArgb(252, 242, 224) : Color.FromArgb(248, 230, 222);
                _btnActivate.Cursor = Cursors.Hand;
            }
        }

        private void OnActivateClick(object sender, EventArgs e)
        {
            OpenActivationDialog();
        }

        private void OpenActivationDialog()
        {
            using (ActivationForm f = new ActivationForm())
            {
                if (f.ShowDialog(this) == DialogResult.OK)
                {
                    _license = LicenseService.Validate(f.LicenseCode);
                    UpdateActivationUi();
                }
            }
        }

        private bool EnsureActivated()
        {
            if (_license.Valid && _license.Expiry.HasValue && _license.Expiry.Value < DateTime.Today)
            {
                _license = LicenseService.Validate(_license.Code);
                UpdateActivationUi();
            }
            if (_license != null && _license.Valid) return true;
            TrialStatus trial = TrialService.GetStatus();
            if (trial != null && trial.TrialActive) return true;
            string msg = "软件尚未激活，试用期已结束";
            if (_license != null && !string.IsNullOrEmpty(_license.Error) && _license.Error != "未激活")
            {
                msg += "：" + _license.Error;
            }
            msg += "。\r\n请点击窗口底部「激活」按钮，查看机器码并输入激活码后再打印。";
            Localization.ShowMessageBox(this, msg, "需要激活", MessageBoxButtons.OK, MessageBoxIcon.Information);
            OpenActivationDialog();
            return _license != null && _license.Valid;
        }

        // ============================================================
        // Excel
        // ============================================================

        private void OnOpenExcelClick(object sender, EventArgs e)
        {
            if (_loadingExcel || _printing) return;
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "选择数据源 Excel";
                dlg.Filter = "Excel 文件 (*.xlsx;*.xls;*.xlsm)|*.xlsx;*.xls;*.xlsm|所有文件 (*.*)|*.*";
                dlg.CheckFileExists = true;
                dlg.Multiselect = false;
                string dir = "";
                try { if (!string.IsNullOrEmpty(_settings.ExcelPath)) dir = Path.GetDirectoryName(_settings.ExcelPath); } catch { }
                if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir)) dlg.InitialDirectory = dir;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                string file = dlg.FileName;
                if (!ConfirmDiscardTempEdits("切换到其他 Excel 文件")) return;
                _settings.ExcelPath = file;
                _settings.SheetName = "";
                _lblExcelPath.Text = file;
                _tip.SetToolTip(_lblExcelPath, file);
                LoadExcelAsync(file, null, true, true);
            }
        }

        private void LoadExcelAsync(string path, string preferredSheet, bool showErrors, bool resetColumnOrder)
        {
            if (_loadingExcel || _printing) return;
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                if (showErrors) Localization.ShowMessageBox(this, "Excel 文件不存在：\r\n" + path, "打开 Excel", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string lockMessage = GetExcelLockMessage(path);
            if (!string.IsNullOrEmpty(lockMessage))
            {
                SetStatus("Excel 被占用，请关闭 Excel 后重试");
                if (showErrors)
                {
                    Localization.ShowMessageBox(this, lockMessage, "Excel 被占用", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                return;
            }

            _loadingExcel = true;
            _excelLoadVersion++;
            int version = _excelLoadVersion;
            string sheet = preferredSheet ?? "";
            bool formulaNow = _settings.FormulaCurrentDate;
            _lblExcelPath.Text = path;
            _tip.SetToolTip(_lblExcelPath, path);
            _settings.ExcelPath = path;
            SetStatus("正在读取 Excel（不触发公式重算）…");
            ApplyBusyUi();

            BackgroundWorker w = new BackgroundWorker();
            w.DoWork += delegate(object s, DoWorkEventArgs e)
            {
                ExcelLoadResult r = new ExcelLoadResult();
                r.Path = path;
                r.Sheet = sheet;
                r.ResetColumnOrder = resetColumnOrder;
                try
                {
                    r.Data = ExcelReader.Read(path, string.IsNullOrEmpty(sheet) ? null : sheet, formulaNow);
                }
                catch (Exception ex)
                {
                    r.Error = ex;
                }
                e.Result = r;
            };
            w.RunWorkerCompleted += delegate(object s, RunWorkerCompletedEventArgs e)
            {
                _loadingExcel = false;
                if (_closing || this.IsDisposed) return;
                if (e.Error != null)
                {
                    ApplyBusyUi();
                    SetStatus("读取 Excel 失败");
                    if (showErrors) Localization.ShowMessageBox(this, "读取 Excel 失败：\r\n" + e.Error.Message, "打开 Excel", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                ExcelLoadResult r = e.Result as ExcelLoadResult;
                if (r == null)
                {
                    ApplyBusyUi();
                    return;
                }
                if (r.Error != null)
                {
                    ApplyBusyUi();
                    SetStatus("读取 Excel 失败");
                    if (showErrors)
                    {
                        string em = r.Error.Message ?? "";
                        if (ContainsAny(em, "being used", "正在使用", "sharing violation", "0x80070020", "0x80070021"))
                        {
                            Localization.ShowMessageBox(this, "Excel 文件正在被 Excel/WPS 占用，请关闭 Excel 后重试。", "打开 Excel", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        }
                        else
                        {
                            Localization.ShowMessageBox(this, "读取 Excel 失败：\r\n" + em, "打开 Excel", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                    return;
                }
                if (version != _excelLoadVersion)
                {
                    ApplyBusyUi();
                    return;
                }
                ApplyLoadedData(r);
                ApplyBusyUi();
            };
            w.RunWorkerAsync();
            ApplyBusyUi();
        }

        private void ApplyLoadedData(ExcelLoadResult r)
        {
            SheetData d = r.Data;
            EnsureRowShape(d);
            _printCountCol = FindPrintCountColumn(d.Columns);
            _serialCountCol = FindSerialCountColumn(d.Columns);
            _data = d;
            _hasTempEdits = false;
            _lastCheckedDataIndex = -1;
            bool oldSuppress = _suppressEvents;
            _suppressEvents = true;
            try
            {
                _settings.SheetName = d.SheetName;
                _settings.ExcelPath = r.Path;
                _lblExcelPath.Text = r.Path;
                _tip.SetToolTip(_lblExcelPath, r.Path);

                _cmbSheet.Items.Clear();
                foreach (string sname in d.SheetNames)
                {
                    _cmbSheet.Items.Add(sname);
                }
                _cmbSheet.SelectedItem = d.SheetName;

                _txtSearch.Text = "";
                _cmbSearchColumn.Items.Clear();
                _cmbSearchColumn.Items.Add(Localization.Translate("全部列"));
                foreach (string c in d.Columns) _cmbSearchColumn.Items.Add(c);
                _cmbSearchColumn.SelectedIndex = 0;

                _columnIndex = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < d.Columns.Length; i++)
                {
                    if (!_columnIndex.ContainsKey(d.Columns[i])) _columnIndex[d.Columns[i]] = i;
                }

                _searchBlob = new string[d.Rows.Count];
                for (int i = 0; i < d.Rows.Count; i++)
                {
                    string[] vals = d.Rows[i].Values;
                    string[] lower = new string[vals.Length];
                    for (int c = 0; c < vals.Length; c++)
                    {
                        lower[c] = (vals[c] ?? "").ToLowerInvariant();
                    }
                    _searchBlob[i] = string.Join("\u0001", lower);
                }

                RebuildGridColumns(d);
            }
            finally
            {
                _suppressEvents = oldSuppress;
            }

            ApplyAutoMapping();
            UpdateMappingLabel();
            ApplyFilter(true);
                ApplyColumnLayout(r.ResetColumnOrder);
            SchedulePreview();
            SetStatus("已加载 " + d.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) + " 行 × " +
                      d.Columns.Length + " 列，读取用时 " + (d.ElapsedMs / 1000.0).ToString("0.00", CultureInfo.InvariantCulture) + " 秒" +
                      (_printCountCol < 0
                        ? (_defaultCopiesEnabled
                            ? "；未找到「打印份数」列，勾选后按默认份数 " + GetDefaultCopiesValue() + " 份"
                            : "；未找到「打印份数」列，勾选后每行按 1 张打印")
                        : ""));
            SaveSettings();
            ApplyBusyUi();
        }

        private int GetDefaultCopiesValue()
        {
            if (_numDefaultCopies != null) return (int)_numDefaultCopies.Value;
            return Math.Max(1, _settings == null ? 1 : _settings.DefaultCopies);
        }

        private static string NormalizeHeaderName(string name)
        {
            if (name == null) return "";
            string normalized;
            try { normalized = name.Normalize(NormalizationForm.FormKC); }
            catch { normalized = name; }
            StringBuilder sb = new StringBuilder(normalized.Length);
            for (int i = 0; i < normalized.Length; i++)
            {
                char c = normalized[i];
                if (char.IsWhiteSpace(c) || c == '\u200B' || c == '\uFEFF') continue;
                sb.Append(c);
            }
            return sb.ToString();
        }

        private static int FindPrintCountColumn(string[] columns)
        {
            if (columns == null) return -1;
            for (int i = 0; i < columns.Length; i++)
            {
                if (string.Equals(NormalizeHeaderName(columns[i]), "打印份数", StringComparison.OrdinalIgnoreCase)) return i;
            }
            return -1;
        }

        private static int FindSerialCountColumn(string[] columns)
        {
            if (columns == null) return -1;
            for (int i = 0; i < columns.Length; i++)
            {
                if (string.Equals(NormalizeHeaderName(columns[i]), "序列号数量", StringComparison.OrdinalIgnoreCase)) return i;
            }
            return -1;
        }

        private int GetSerialCount(RowData row)
        {
            if (row == null || _serialCountCol < 0 || row.Values == null || _serialCountCol >= row.Values.Length) return 1;
            int n;
            if (int.TryParse((row.Values[_serialCountCol] ?? "").Trim(), out n) && n > 0)
            {
                if (n > 9999) n = 9999;
                return n;
            }
            return 1;
        }

        private int FindColumnIndexForName(string name)
        {
            if (string.IsNullOrEmpty(name)) return -1;
            int index;
            if (_columnIndex.TryGetValue(name, out index)) return index;
            if (_data == null || _data.Columns == null) return -1;
            string normalized = NormalizeHeaderName(name);
            for (int i = 0; i < _data.Columns.Length; i++)
            {
                if (string.Equals(NormalizeHeaderName(_data.Columns[i]), normalized, StringComparison.OrdinalIgnoreCase))
                {
                    return i;
                }
            }
            return -1;
        }

        private static bool TryParseCopies(string raw, out int copies)
        {
            copies = 0;
            if (raw == null) return false;
            string s = raw.Normalize(NormalizationForm.FormKC).Trim();
            if (s.Length == 0) return false;
            int v;
            if (int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out v))
            {
                if (v > 0) { copies = v; return true; }
                return false;
            }
            double d;
            if (double.TryParse(s, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out d))
            {
                if (d >= 1 && d <= int.MaxValue && Math.Abs(d - Math.Round(d)) < 1e-9)
                {
                    copies = (int)Math.Round(d);
                    return true;
                }
            }
            return false;
        }

        private int GetEffectiveCopies(RowData row, out bool usedDefault, out string raw)
        {
            usedDefault = false;
            raw = "";
            if (row != null && _printCountCol >= 0 && row.Values != null && _printCountCol < row.Values.Length)
            {
                raw = row.Values[_printCountCol] ?? "";
                int parsed;
                if (TryParseCopies(raw, out parsed))
                {
                    return parsed;
                }
            }
            if (row != null && row.Checked)
            {
                usedDefault = true;
                return _defaultCopiesEnabled ? GetDefaultCopiesValue() : 1;
            }
            return 0;
        }

        private string GetPrintCountDisplayValue(RowData row, out bool usedDefault)
        {
            usedDefault = false;
            if (row == null || _printCountCol < 0 || row.Values == null || _printCountCol >= row.Values.Length)
            {
                return "";
            }
            string raw = row.Values[_printCountCol] ?? "";
            int parsed;
            if (TryParseCopies(raw, out parsed)) return raw;
            if (row.Checked)
            {
                usedDefault = true;
                return (_defaultCopiesEnabled ? GetDefaultCopiesValue() : 1).ToString(CultureInfo.InvariantCulture);
            }
            return raw;
        }

        private string GetPreviewPrintCountText(RowData row, out bool usedDefault, out bool invalid)
        {
            usedDefault = false;
            invalid = false;
            if (row == null) { invalid = true; return "未填写"; }
            string raw = "";
            if (_printCountCol >= 0 && row.Values != null && _printCountCol < row.Values.Length)
            {
                raw = row.Values[_printCountCol] ?? "";
            }
            int parsed;
            if (TryParseCopies(raw, out parsed)) return parsed.ToString(CultureInfo.InvariantCulture);
            if (row.Checked)
            {
                usedDefault = true;
                return (_defaultCopiesEnabled ? GetDefaultCopiesValue() : 1).ToString(CultureInfo.InvariantCulture) + "（默认）";
            }
            invalid = true;
            if (string.IsNullOrWhiteSpace(raw)) return "未填写";
            return raw.Trim() + "（无效）";
        }

        private static void EnsureRowShape(SheetData d)
        {
            if (d == null || d.Rows == null) return;
            int colCount = d.Columns == null ? 0 : d.Columns.Length;
            for (int r = 0; r < d.Rows.Count; r++)
            {
                RowData row = d.Rows[r];
                if (row == null) continue;
                if (row.Values == null)
                {
                    row.Values = new string[colCount];
                }
                else if (row.Values.Length != colCount)
                {
                    string[] nv = new string[colCount];
                    Array.Copy(row.Values, nv, Math.Min(row.Values.Length, colCount));
                    row.Values = nv;
                }
                row.Modified = new bool[colCount];
            }
        }

        private void RebuildGridColumns(SheetData d)
        {
            bool oldSuppress = _suppressEvents;
            _suppressEvents = true;
            try
            {
                _grid.RowCount = 0;
                _grid.CurrentCell = null;
                _grid.Columns.Clear();

                DataGridViewTextBoxColumn chk = new DataGridViewTextBoxColumn();
                chk.Name = "sel";
                chk.HeaderText = "选";
                chk.Width = 48;
                chk.MinimumWidth = 48;
                chk.Frozen = true;
                chk.SortMode = DataGridViewColumnSortMode.NotSortable;
                chk.ReadOnly = true;
                chk.ValueType = typeof(string);
                chk.Resizable = DataGridViewTriState.False;
                chk.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter;
                chk.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                chk.DefaultCellStyle.Padding = new Padding(0);
                chk.ToolTipText = "点击整格即可勾选或取消";
                _grid.Columns.Add(chk);

                for (int i = 0; i < d.Columns.Length; i++)
                {
                    DataGridViewTextBoxColumn col = new DataGridViewTextBoxColumn();
                    col.HeaderText = d.Columns[i];
                    col.Name = "c" + i;
                    col.ReadOnly = false;
                    col.SortMode = DataGridViewColumnSortMode.NotSortable;
                    col.AutoSizeMode = DataGridViewAutoSizeColumnMode.None;
                    col.Width = 96;
                    col.MinimumWidth = 50;
                    col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
                    _grid.Columns.Add(col);
                }
                _grid.ClearSelection();
            }
            finally
            {
                _suppressEvents = oldSuppress;
            }
        }

        private void OnSheetSelectionChanged(object sender, EventArgs e)
        {
            if (_suppressEvents || _loadingExcel || _printing) return;
            if (_data == null || _cmbSheet.SelectedItem == null) return;
            string sheet = _cmbSheet.SelectedItem.ToString();
            if (string.Equals(sheet, _data.SheetName, StringComparison.Ordinal)) return;
            if (!ConfirmDiscardTempEdits("切换工作表"))
            {
                _suppressEvents = true;
                try { _cmbSheet.SelectedItem = _data.SheetName; }
                finally { _suppressEvents = false; }
                return;
            }
            LoadExcelAsync(_settings.ExcelPath, sheet, true, true);
        }

        // ============================================================
        // search / filter / grid
        // ============================================================

        private void OnSearchTextChanged(object sender, EventArgs e)
        {
            if (_suppressEvents || _data == null) return;
            _searchTimer.Stop();
            _searchTimer.Start();
        }

        private void OnSearchColumnChanged(object sender, EventArgs e)
        {
            if (_suppressEvents || _data == null) return;
            _searchTimer.Stop();
            _searchTimer.Start();
        }

        private void OnSearchTimerTick(object sender, EventArgs e)
        {
            _searchTimer.Stop();
            ApplyFilter(false);
        }

        private void OnClearSearch(object sender, EventArgs e)
        {
            if (_data == null) return;
            bool filterActive = !string.IsNullOrEmpty((_txtSearch.Text ?? "").Trim());
            if (filterActive && _selectedCount > 0)
            {
                string prompt = "清空筛选条件后，是否保留当前已勾选的 " + _selectedCount + " 行？\r\n\r\n" +
                                "是：保留勾选\r\n否：取消全部勾选\r\n取消：不放弃清空筛选";
                DialogResult answer = Localization.ShowMessageBox(this, prompt, "清空筛选",
                    MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question, MessageBoxDefaultButton.Button1);
                if (answer == DialogResult.Cancel) return;
                if (answer == DialogResult.No)
                {
                    for (int i = 0; i < _data.Rows.Count; i++) _data.Rows[i].Checked = false;
                    _lastCheckedDataIndex = -1;
                }
            }
            if (_searchTimer != null) _searchTimer.Stop();
            _suppressEvents = true;
            try
            {
                _txtSearch.Text = "";
                _cmbSearchColumn.SelectedIndex = 0;
            }
            finally
            {
                _suppressEvents = false;
            }
            ApplyFilter(false);
        }

        private List<int> ComputeFilteredRows()
        {
            List<int> list = new List<int>();
            if (_data == null) return list;

            string text = _txtSearch.Text ?? "";
            string[] keywords = text.Split(new char[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            int searchCol = _cmbSearchColumn.SelectedIndex - 1;
            if (keywords.Length == 0)
            {
                for (int i = 0; i < _data.Rows.Count; i++) list.Add(i);
                return list;
            }
            for (int i = 0; i < keywords.Length; i++) keywords[i] = keywords[i].ToLowerInvariant();

            bool allColumns = searchCol < 0;
            for (int r = 0; r < _data.Rows.Count; r++)
            {
                bool ok = true;
                if (allColumns)
                {
                    string blob = _searchBlob[r] ?? "";
                    for (int k = 0; k < keywords.Length; k++)
                    {
                        if (blob.IndexOf(keywords[k], StringComparison.Ordinal) < 0) { ok = false; break; }
                    }
                }
                else
                {
                    string[] vals = _data.Rows[r].Values;
                    string v = searchCol < vals.Length ? (vals[searchCol] ?? "").ToLowerInvariant() : "";
                    for (int k = 0; k < keywords.Length; k++)
                    {
                        if (v.IndexOf(keywords[k], StringComparison.Ordinal) < 0) { ok = false; break; }
                    }
                }
                if (ok) list.Add(r);
            }
            return list;
        }

        private void PositionAddTemporaryRowButton()
        {
            if (_btnAddTemporaryRow == null || _grid == null || _grid.IsDisposed) return;
            if (_data == null)
            {
                _btnAddTemporaryRow.Visible = false;
                return;
            }
            _btnAddTemporaryRow.Visible = true;
            int clientHeight = _grid.ClientSize.Height;
            int y;
            if (_grid.RowCount > 0)
            {
                Rectangle rr = _grid.GetRowDisplayRectangle(_grid.RowCount - 1, true);
                y = rr.Height > 0 ? rr.Bottom + 2 : clientHeight - _btnAddTemporaryRow.Height - 2;
            }
            else y = _grid.ColumnHeadersHeight + 2;
            if (y + _btnAddTemporaryRow.Height > clientHeight - 2)
                y = clientHeight - _btnAddTemporaryRow.Height - 2;
            if (y < 0) y = 0;
            int x = 4;
            Rectangle colRect = _grid.GetColumnDisplayRectangle(0, true);
            if (colRect.Width > 0) x = colRect.Left + (colRect.Width - _btnAddTemporaryRow.Width) / 2;
            _btnAddTemporaryRow.Location = new Point(x, y);
            _btnAddTemporaryRow.BringToFront();
        }

        private void AddTemporaryRow()
        {
            if (_grid == null || _data == null || _printing) return;
            if (_grid.Columns.Count == 0 || _data.Columns == null || _data.Columns.Length == 0) return;
            if (_searchTimer != null) _searchTimer.Stop();
            bool filterActive = !string.IsNullOrWhiteSpace(_txtSearch.Text) || _cmbSearchColumn.SelectedIndex > 0;
            if (filterActive)
            {
                bool oldSuppress = _suppressEvents;
                _suppressEvents = true;
                try
                {
                    _txtSearch.Text = "";
                    _cmbSearchColumn.SelectedIndex = 0;
                }
                finally { _suppressEvents = oldSuppress; }
            }
            int next = 1;
            for (int i = 0; i < _data.Rows.Count; i++)
            {
                RowData existing = _data.Rows[i];
                if (existing != null && existing.SourceRowIndex >= next) next = existing.SourceRowIndex + 1;
            }
            RowData row = new RowData();
            row.Values = new string[_data.Columns.Length];
            for (int c = 0; c < row.Values.Length; c++) row.Values[c] = "";
            row.Checked = false;
            row.SourceRowIndex = next;
            row.Modified = new bool[_data.Columns.Length];
            _data.Rows.Add(row);
            int newIndex = _data.Rows.Count - 1;
            _hasTempEdits = true;
            RefreshSearchBlob(newIndex);
            ApplyFilter(false);
            int visibleIndex = _visibleRows.IndexOf(newIndex);
            if (visibleIndex >= 0 && _grid.Columns.Count > 0)
            {
                int col = _grid.Columns.Count > 1 ? 1 : 0;
                bool oldSuppress = _suppressEvents;
                _suppressEvents = true;
                try
                {
                    _grid.CurrentCell = _grid[col, visibleIndex];
                    try { _grid.FirstDisplayedScrollingRowIndex = visibleIndex; } catch { }
                }
                finally { _suppressEvents = oldSuppress; }
            }
            UpdatePreviewCopiesLabel();
            UpdateSelectedCount();
            UpdatePrintOverview();
            SchedulePreview();
            SetStatus(Localization.Format("row.add.status", next));
        }

        private void ApplyFilter(bool resetSelection)
        {
            if (_data == null) return;
            _lastWarningRowIndex = -1;

            int keepDataIndex = -1;
            if (!resetSelection && _grid.CurrentRow != null)
            {
                int gi = _grid.CurrentRow.Index;
                if (gi >= 0 && gi < _visibleRows.Count) keepDataIndex = _visibleRows[gi];
            }

            List<int> newList = ComputeFilteredRows();
            bool oldSuppress = _suppressEvents;
            _suppressEvents = true;
            try
            {
                _grid.RowCount = 0;
                _grid.CurrentCell = null;
                _visibleRows.Clear();
                _visibleRows.AddRange(newList);
                _grid.RowCount = _visibleRows.Count;

                if (_visibleRows.Count > 0)
                {
                    int target = 0;
                    if (!resetSelection && keepDataIndex >= 0)
                    {
                        int found = _visibleRows.IndexOf(keepDataIndex);
                        if (found >= 0) target = found;
                    }
                    int col = _grid.Columns.Count > 1 ? 1 : 0;
                    if (_grid.Columns.Count > 0)
                    {
                        _grid.CurrentCell = _grid[col, target];
                    }
                }
                else
                {
                    _grid.ClearSelection();
                }
            }
            finally
            {
                _suppressEvents = oldSuppress;
            }

            _grid.Invalidate();
            UpdateSelectedCount();
            RefreshControlStates();
            SchedulePreview();
        }

        private void OnGridCellValueNeeded(object sender, DataGridViewCellValueEventArgs e)
        {
            if (_data == null) return;
            if (e.RowIndex < 0 || e.RowIndex >= _visibleRows.Count) return;
            int di = _visibleRows[e.RowIndex];
            if (di < 0 || di >= _data.Rows.Count) return;
            RowData row = _data.Rows[di];
            if (e.ColumnIndex == 0)
            {
                e.Value = row.Checked ? "☑" : "☐";
            }
            else
            {
                int ci = e.ColumnIndex - 1;
                string raw = (ci >= 0 && row.Values != null && ci < row.Values.Length) ? (row.Values[ci] ?? "") : "";
                if (ci == _printCountCol)
                {
                    bool usedDefault;
                    e.Value = GetPrintCountDisplayValue(row, out usedDefault);
                }
                else
                {
                    e.Value = raw;
                }
            }
        }

        private void OnGridCellValuePushed(object sender, DataGridViewCellValueEventArgs e)
        {
            if (_data == null) return;
            if (e.RowIndex < 0 || e.RowIndex >= _visibleRows.Count) return;
            int di = _visibleRows[e.RowIndex];
            if (di < 0 || di >= _data.Rows.Count) return;
            RowData row = _data.Rows[di];
            if (e.ColumnIndex == 0)
            {
                bool v = false;
                if (e.Value is bool) v = (bool)e.Value;
                else if (e.Value is CheckState) v = ((CheckState)e.Value) == CheckState.Checked;
                else if (e.Value is string) v = string.Equals(e.Value.ToString(), "☑", StringComparison.Ordinal);
                SetRowCheckedFromGrid(e.RowIndex, v);
                return;
            }
            int ci = e.ColumnIndex - 1;
            if (ci < 0 || row.Values == null || ci >= row.Values.Length) return;
            row.Values[ci] = e.Value == null ? "" : Convert.ToString(e.Value);
            if (row.Modified == null || row.Modified.Length <= ci)
            {
                row.Modified = new bool[_data.Columns.Length];
            }
            row.Modified[ci] = true;
            _hasTempEdits = true;
            RefreshSearchBlob(di);
            _grid.InvalidateCell(e.ColumnIndex, e.RowIndex);
            UpdatePreviewCopiesLabel();
            if (ci == _printCountCol)
            {
                SetStatus("已临时修改第 " + row.SourceRowIndex + " 行打印份数；有效时按此份数打印，不会写回 Excel。");
            }
            else
            {
                SetStatus("已临时修改第 " + row.SourceRowIndex + " 行；只影响本次打印，不写入 Excel。");
            }
            SchedulePreview();
        }

        private void SetRowCheckedFromGrid(int rowIndex, bool v)
        {
            if (_data == null) return;
            if (rowIndex < 0 || rowIndex >= _visibleRows.Count) return;
            int di = _visibleRows[rowIndex];
            if (di < 0 || di >= _data.Rows.Count) return;
            RowData row = _data.Rows[di];
            if (row == null) return;
            if (v)
            {
                if (!_multiSelectMode)
                {
                    for (int i = 0; i < _data.Rows.Count; i++)
                    {
                        if (i == di) continue;
                        RowData other = _data.Rows[i];
                        if (other != null && other.Checked) other.Checked = false;
                    }
                }
                row.Checked = true;
                _lastCheckedDataIndex = di;
            }
            else
            {
                row.Checked = false;
                if (_lastCheckedDataIndex == di)
                {
                    _lastCheckedDataIndex = FindLastCheckedDataIndex();
                }
            }
            try
            {
                if (!_multiSelectMode && v) _grid.Invalidate();
                else _grid.InvalidateRow(rowIndex);
            }
            catch { }
            UpdateSelectedCount();
            UpdatePreviewCopiesLabel();
        }

        private void OnGridCellMouseClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (e.Button != MouseButtons.Left) return;
            if (_data == null || e.RowIndex < 0 || e.ColumnIndex != 0) return;
            if (_loadingExcel || _openingTemplate || _printing) return;
            if (e.RowIndex >= _visibleRows.Count) return;
            int di = _visibleRows[e.RowIndex];
            if (di < 0 || di >= _data.Rows.Count) return;
            RowData row = _data.Rows[di];
            if (row == null) return;
            SetRowCheckedFromGrid(e.RowIndex, !row.Checked);
        }

        private void OnGridKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Space) return;
            if (_data == null || _grid == null || _grid.CurrentCell == null || _grid.CurrentCell.ColumnIndex != 0) return;
            if (_loadingExcel || _openingTemplate || _printing) return;
            int rowIndex = _grid.CurrentCell.RowIndex;
            if (rowIndex < 0 || rowIndex >= _visibleRows.Count) return;
            int di = _visibleRows[rowIndex];
            if (di < 0 || di >= _data.Rows.Count) return;
            RowData row = _data.Rows[di];
            if (row == null) return;
            e.Handled = true;
            e.SuppressKeyPress = true;
            SetRowCheckedFromGrid(rowIndex, !row.Checked);
        }

        private void OnGridCellMouseEnter(object sender, DataGridViewCellEventArgs e)
        {
            if (_grid == null) return;
            if (e.ColumnIndex == 0 && e.RowIndex >= 0) _grid.Cursor = Cursors.Hand;
        }

        private void OnGridCellMouseLeave(object sender, DataGridViewCellEventArgs e)
        {
            if (_grid == null) return;
            if (e.ColumnIndex == 0) _grid.Cursor = Cursors.Default;
        }

        private void OnGridCellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            if (_data == null || e.Graphics == null || e.ColumnIndex != 0 || e.RowIndex < 0) return;
            if (e.RowIndex >= _visibleRows.Count) return;
            int di = _visibleRows[e.RowIndex];
            if (di < 0 || di >= _data.Rows.Count) return;
            RowData row = _data.Rows[di];
            if (row == null) return;

            e.Paint(e.ClipBounds, DataGridViewPaintParts.All & ~DataGridViewPaintParts.ContentForeground);

            Rectangle cell = e.CellBounds;
            const int boxSize = 22;
            Rectangle box = new Rectangle(
                cell.Left + (cell.Width - boxSize) / 2,
                cell.Top + (cell.Height - boxSize) / 2,
                boxSize, boxSize);

            Graphics g = e.Graphics;
            SmoothingMode oldMode = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            try
            {
                Color fill = row.Checked ? Accent : Color.White;
                Color border = row.Checked ? Accent : Color.FromArgb(148, 159, 172);
                using (GraphicsPath path = CreateRoundedRect(box, 4))
                {
                    using (SolidBrush brush = new SolidBrush(fill)) g.FillPath(brush, path);
                    using (Pen pen = new Pen(border, 1.0f)) g.DrawPath(pen, path);
                }
                if (row.Checked)
                {
                    using (Pen pen = new Pen(Color.White, 2.5f))
                    {
                        pen.StartCap = LineCap.Round;
                        pen.EndCap = LineCap.Round;
                        pen.LineJoin = LineJoin.Round;
                        float s = box.Width;
                        PointF[] points =
                        {
                            new PointF(box.Left + s * 0.22f, box.Top + s * 0.52f),
                            new PointF(box.Left + s * 0.43f, box.Top + s * 0.73f),
                            new PointF(box.Left + s * 0.79f, box.Top + s * 0.27f)
                        };
                        g.DrawLines(pen, points);
                    }
                }
            }
            finally
            {
                g.SmoothingMode = oldMode;
            }
            e.Handled = true;
        }

        private static GraphicsPath CreateRoundedRect(Rectangle r, int radius)
        {
            GraphicsPath path = new GraphicsPath();
            int d = radius * 2;
            path.AddArc(r.Left, r.Top, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Top, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.Left, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private void RefreshSearchBlob(int dataIndex)
        {
            if (_data == null || dataIndex < 0 || dataIndex >= _data.Rows.Count) return;
            if (_searchBlob == null || _searchBlob.Length != _data.Rows.Count)
            {
                _searchBlob = new string[_data.Rows.Count];
            }
            string[] vals = _data.Rows[dataIndex].Values ?? new string[0];
            string[] lower = new string[vals.Length];
            for (int c = 0; c < vals.Length; c++)
            {
                lower[c] = (vals[c] ?? "").ToLowerInvariant();
            }
            _searchBlob[dataIndex] = string.Join("\u0001", lower);
        }

        private void OnGridCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (_data == null || e.RowIndex < 0) return;
            if (e.RowIndex >= _visibleRows.Count) return;
            int di = _visibleRows[e.RowIndex];
            if (di < 0 || di >= _data.Rows.Count) return;
            RowData row = _data.Rows[di];
            int ci = e.ColumnIndex - 1;
            bool checkedRow = row.Checked;
            bool modified = ci >= 0 && row.Modified != null && ci < row.Modified.Length && row.Modified[ci];
            bool fallback = false;
            bool warning = false;
            if (ci >= 0)
            {
                warning = _grid.CurrentRow != null && _grid.CurrentRow.Index == e.RowIndex &&
                          IsMissingRequiredSourceCell(row, ci);
                if (ci == _printCountCol)
                {
                    string raw = (row.Values != null && ci < row.Values.Length) ? (row.Values[ci] ?? "") : "";
                    int parsed;
                    fallback = checkedRow && !TryParseCopies(raw, out parsed);
                }
            }
            DataGridViewCellStyle style = null;
            if (warning)
            {
                style = fallback ? _warningFallbackCellStyle : _warningCellStyle;
            }
            else if (modified)
            {
                style = fallback ? _modifiedFallbackCellStyle : _modifiedCellStyle;
            }
            else if (fallback)
            {
                style = _checkedFallbackCellStyle;
            }
            else if (checkedRow)
            {
                style = _checkedCellStyle;
            }
            if (style != null) e.CellStyle = style;
        }

        private void OnGridCellToolTipTextNeeded(object sender, DataGridViewCellToolTipTextNeededEventArgs e)
        {
            if (_data == null || e.RowIndex < 0 || e.RowIndex >= _visibleRows.Count) return;
            if (e.ColumnIndex <= 0) return;
            int ci = e.ColumnIndex - 1;
            if (ci != _printCountCol) return;
            int di = _visibleRows[e.RowIndex];
            if (di < 0 || di >= _data.Rows.Count) return;
            RowData row = _data.Rows[di];
            string raw = (row.Values != null && ci < row.Values.Length) ? (row.Values[ci] ?? "") : "";
            int parsed;
            if (TryParseCopies(raw, out parsed)) return;
            bool blank = string.IsNullOrWhiteSpace(raw);
            string rawText = blank ? "空" : "「" + raw + "」";
            if (row.Checked)
            {
                if (_defaultCopiesEnabled)
                {
                    e.ToolTipText = "已勾选；列表份数为" + rawText + "，将按默认份数 " +
                                    GetDefaultCopiesValue() + " 份打印。可直接输入有效份数。";
                }
                else
                {
                    e.ToolTipText = "已勾选；列表份数为" + rawText + "，且默认份数已停用；将按 1 张打印。可直接输入有效份数。";
                }
            }
            else
            {
                if (_defaultCopiesEnabled)
                {
                    e.ToolTipText = "Excel 原值为" + rawText + "；未勾选时保持原值，勾选后才会按默认份数 " +
                                    GetDefaultCopiesValue() + " 份显示/打印。";
                }
                else
                {
                    e.ToolTipText = "Excel 原值为" + rawText + "；未勾选时保持原值；勾选后若仍为空/无效，将按 1 张打印。";
                }
            }
        }

        private void OnGridDirtyStateChanged(object sender, EventArgs e)
        {
            if (_grid.IsCurrentCellDirty && _grid.CurrentCell != null && _grid.CurrentCell.ColumnIndex == 0)
            {
                _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
            }
        }

        // ============================================================
        // column layout / visibility
        // ============================================================

        private List<DataGridViewColumn> GetDataColumnsInDisplayOrder()
        {
            List<DataGridViewColumn> list = new List<DataGridViewColumn>();
            if (_grid == null) return list;
            for (int i = 1; i < _grid.Columns.Count; i++) list.Add(_grid.Columns[i]);
            list.Sort(delegate(DataGridViewColumn a, DataGridViewColumn b)
            {
                return a.DisplayIndex.CompareTo(b.DisplayIndex);
            });
            return list;
        }

        private void ApplyColumnLayout(bool resetOrder)
        {
            if (_grid == null || _data == null) return;
            bool oldSuppress = _suppressEvents;
            _suppressEvents = true;
            _applyingColumnLayout = true;
            try
            {
                if (_layoutSaveTimer != null) _layoutSaveTimer.Stop();
                Dictionary<string, ColumnLayoutItem> saved = new Dictionary<string, ColumnLayoutItem>(StringComparer.OrdinalIgnoreCase);
                foreach (ColumnLayoutItem item in _settings.ColumnLayout)
                {
                    if (item == null || string.IsNullOrEmpty(item.Name) || saved.ContainsKey(item.Name)) continue;
                    saved[item.Name] = item;
                }

                for (int i = 1; i < _grid.Columns.Count; i++) _grid.Columns[i].Visible = true;

                HashSet<string> hiddenNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                List<DataGridViewColumn> autoFit = new List<DataGridViewColumn>();
                for (int i = 1; i < _grid.Columns.Count; i++)
                {
                    DataGridViewColumn col = _grid.Columns[i];
                    ColumnLayoutItem item;
                    if (saved.TryGetValue(col.HeaderText ?? "", out item))
                    {
                        if (item.Width >= 30) col.Width = Math.Min(2000, item.Width);
                        if (item.Hidden) hiddenNames.Add(col.HeaderText ?? "");
                    }
                    else
                    {
                        autoFit.Add(col);
                    }
                }

                if (resetOrder)
                {
                    int display = 1;
                    for (int i = 1; i < _grid.Columns.Count; i++)
                    {
                        try { _grid.Columns[i].DisplayIndex = display; } catch { }
                        display++;
                    }
                }
                else
                {
                    List<DataGridViewColumn> desired = new List<DataGridViewColumn>();
                    foreach (ColumnLayoutItem item in _settings.ColumnLayout)
                    {
                        if (item == null || string.IsNullOrEmpty(item.Name)) continue;
                        DataGridViewColumn found = null;
                        for (int i = 1; i < _grid.Columns.Count; i++)
                        {
                            if (!desired.Contains(_grid.Columns[i]) &&
                                string.Equals(_grid.Columns[i].HeaderText, item.Name, StringComparison.OrdinalIgnoreCase))
                            {
                                found = _grid.Columns[i];
                                break;
                            }
                        }
                        if (found != null) desired.Add(found);
                    }
                    List<DataGridViewColumn> remaining = new List<DataGridViewColumn>();
                    for (int i = 1; i < _grid.Columns.Count; i++)
                    {
                        if (!desired.Contains(_grid.Columns[i])) remaining.Add(_grid.Columns[i]);
                    }
                    remaining.Sort(delegate(DataGridViewColumn a, DataGridViewColumn b)
                    {
                        return a.DisplayIndex.CompareTo(b.DisplayIndex);
                    });
                    desired.AddRange(remaining);

                    for (int i = 0; i < desired.Count; i++)
                    {
                        try { desired[i].DisplayIndex = i + 1; } catch { }
                    }
                }
                for (int i = 1; i < _grid.Columns.Count; i++)
                {
                    DataGridViewColumn col = _grid.Columns[i];
                    if (hiddenNames.Contains(col.HeaderText ?? "")) col.Visible = false;
                }
                for (int i = 0; i < autoFit.Count; i++)
                {
                    if (!autoFit[i].Visible) continue;
                    try { _grid.AutoResizeColumn(autoFit[i].Index, DataGridViewAutoSizeColumnMode.DisplayedCells); } catch { }
                }
                ApplyFrozenColumns();
                EnsureGridCurrentCellVisible();
            }
            finally
            {
                _applyingColumnLayout = false;
                _suppressEvents = oldSuppress;
            }
            CaptureColumnLayout();
            UpdateColumnSettingsButton();
            ApplyHeaderColors();
        }

        /// <summary>
        /// Freeze a contiguous prefix of visible data columns according to the
        /// saved layout.  The row-select column is always frozen.  Hidden
        /// columns inside the frozen prefix are frozen as well, as DataGridView
        /// requires every column to the left of a frozen column to be frozen.
        /// </summary>
        private void ApplyFrozenColumns()
        {
            if (_grid == null || _grid.Columns.Count == 0) return;
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int freezeVisible = 0;
            foreach (ColumnLayoutItem item in _settings.ColumnLayout)
            {
                if (item == null || string.IsNullOrEmpty(item.Name) || seen.Contains(item.Name)) continue;
                seen.Add(item.Name);
                if (item.Hidden) continue;
                if (item.Frozen) freezeVisible++;
                else break;
            }
            try
            {
                for (int i = 0; i < _grid.Columns.Count; i++) _grid.Columns[i].Frozen = false;
                for (int i = 0; i < _grid.Columns.Count; i++) _grid.Columns[i].Frozen = (i == 0);
            }
            catch { return; }
            List<DataGridViewColumn> byDisplay = new List<DataGridViewColumn>();
            for (int i = 0; i < _grid.Columns.Count; i++) byDisplay.Add(_grid.Columns[i]);
            byDisplay.Sort(delegate(DataGridViewColumn a, DataGridViewColumn b)
            {
                return a.DisplayIndex.CompareTo(b.DisplayIndex);
            });
            int visibleDataSeen = 0;
            bool stopped = false;
            for (int i = 0; i < byDisplay.Count; i++)
            {
                DataGridViewColumn col = byDisplay[i];
                if (col.Index == 0) continue;
                if (!col.Visible && stopped) continue;
                bool freeze = false;
                if (!stopped && visibleDataSeen < freezeVisible)
                {
                    freeze = true;
                    if (col.Visible) visibleDataSeen++;
                }
                else if (col.Visible)
                {
                    stopped = true;
                }
                try { col.Frozen = freeze; } catch { }
            }
        }

        private void EnsureGridCurrentCellVisible()
        {
            if (_grid == null || _grid.CurrentCell == null || _grid.CurrentRow == null) return;
            int currentCol = _grid.CurrentCell.ColumnIndex;
            if (currentCol < 0 || currentCol >= _grid.Columns.Count || _grid.Columns[currentCol].Visible) return;
            int target = -1;
            for (int i = 1; i < _grid.Columns.Count; i++)
            {
                if (_grid.Columns[i].Visible) { target = i; break; }
            }
            if (target < 0) target = 0;
            try { _grid.CurrentCell = _grid[target, _grid.CurrentRow.Index]; } catch { }
        }

        private void CaptureColumnLayout()
        {
            if (_grid == null || _data == null) return;
            List<ColumnLayoutItem> items = new List<ColumnLayoutItem>();
            List<DataGridViewColumn> ordered = GetDataColumnsInDisplayOrder();
            for (int i = 0; i < ordered.Count; i++)
            {
                DataGridViewColumn col = ordered[i];
                ColumnLayoutItem item = new ColumnLayoutItem();
                item.Name = col.HeaderText ?? "";
                item.Width = col.Width;
                item.Hidden = !col.Visible;
                item.Frozen = col.Frozen;
                items.Add(item);
            }
            _settings.ColumnLayout = items;
        }

        private void ScheduleColumnLayoutSave()
        {
            if (_layoutSaveTimer == null) return;
            if (_suppressEvents || _applyingColumnLayout) return;
            _layoutSaveTimer.Stop();
            _layoutSaveTimer.Start();
        }

        private void OnColumnLayoutTimerTick(object sender, EventArgs e)
        {
            if (_layoutSaveTimer != null) _layoutSaveTimer.Stop();
            CaptureColumnLayout();
            SaveSettings();
        }

        private void OnGridColumnDisplayIndexChanged(object sender, DataGridViewColumnEventArgs e)
        {
            if (_suppressEvents || _applyingColumnLayout) return;
            ApplyHeaderColors();
            ScheduleColumnLayoutSave();
        }

        private void OnGridColumnWidthChanged(object sender, DataGridViewColumnEventArgs e)
        {
            if (_suppressEvents || _applyingColumnLayout) return;
            ScheduleColumnLayoutSave();
        }

        private void OnGridColumnHeaderDoubleClick(object sender, DataGridViewCellMouseEventArgs e)
        {
            if (_applyingColumnLayout || _grid == null) return;
            Point pt = _grid.PointToClient(Cursor.Position);
            for (int i = 1; i < _grid.Columns.Count; i++)
            {
                if (!_grid.Columns[i].Visible) continue;
                Rectangle rect = _grid.GetColumnDisplayRectangle(i, false);
                if (rect.Width <= 0) continue;
                if (pt.X >= rect.Right - 6 && pt.X <= rect.Right + 4)
                {
                    try { _grid.AutoResizeColumn(i, DataGridViewAutoSizeColumnMode.DisplayedCells); } catch { }
                    ScheduleColumnLayoutSave();
                    return;
                }
            }
        }

        private int CountHiddenDataColumns()
        {
            int n = 0;
            if (_grid == null) return 0;
            for (int i = 1; i < _grid.Columns.Count; i++)
            {
                if (!_grid.Columns[i].Visible) n++;
            }
            return n;
        }

        private void ApplyHeaderColors()
        {
            if (_grid == null) return;
            int visibleIndex = 0;
            for (int i = 0; i < _grid.Columns.Count; i++)
            {
                DataGridViewColumn col = _grid.Columns[i];
                if (!col.Visible) continue;
                Color color = (visibleIndex % 2 == 0)
                    ? Color.FromArgb(84, 99, 113)
                    : Color.FromArgb(102, 118, 133);
                col.HeaderCell.Style.BackColor = color;
                col.HeaderCell.Style.ForeColor = Color.White;
                col.HeaderCell.Style.SelectionBackColor = color;
                col.HeaderCell.Style.SelectionForeColor = Color.White;
                visibleIndex++;
            }
        }

        private void UpdateColumnSettingsButton()
        {
            if (_btnColumns == null) return;
            int hidden = CountHiddenDataColumns();
            _btnColumns.Text = hidden > 0 ? "列设置(" + hidden + ")" : "列设置…";
        }

        private void HideDataColumn(DataGridViewColumn col)
        {
            if (col == null || col.Index == 0) return;
            col.Visible = false;
            EnsureGridCurrentCellVisible();
            CaptureColumnLayout();
            UpdateColumnSettingsButton();
            ApplyHeaderColors();
            ScheduleColumnLayoutSave();
        }

        private void ShowAllDataColumns()
        {
            if (_grid == null) return;
            for (int i = 1; i < _grid.Columns.Count; i++) _grid.Columns[i].Visible = true;
            CaptureColumnLayout();
            UpdateColumnSettingsButton();
            ApplyHeaderColors();
            ScheduleColumnLayoutSave();
        }

        private void OnColumnSettingsClick(object sender, EventArgs e)
        {
            if (_data == null || _grid == null) return;
            List<DataGridViewColumn> cols = GetDataColumnsInDisplayOrder();
            List<string> names = new List<string>();
            List<bool> visible = new List<bool>();
            for (int i = 0; i < cols.Count; i++)
            {
                names.Add(cols[i].HeaderText ?? "");
                visible.Add(cols[i].Visible);
            }
            using (ColumnSettingsForm f = new ColumnSettingsForm(names, visible))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                List<string> hidden = f.GetHiddenColumns();
                HashSet<string> hiddenSet = new HashSet<string>(hidden, StringComparer.OrdinalIgnoreCase);
                for (int i = 1; i < _grid.Columns.Count; i++)
                {
                    _grid.Columns[i].Visible = !hiddenSet.Contains(_grid.Columns[i].HeaderText ?? "");
                }
                EnsureGridCurrentCellVisible();
                CaptureColumnLayout();
                UpdateColumnSettingsButton();
                ApplyHeaderColors();
                ScheduleColumnLayoutSave();
            }
        }

        private void OnColumnMenuOpening(object sender, System.ComponentModel.CancelEventArgs e)
        {
            if (_columnMenu == null || _grid == null) return;
            _columnMenu.Items.Clear();
            _menuColumnIndex = -1;
            Point pt = _grid.PointToClient(Cursor.Position);
            DataGridView.HitTestInfo hit = _grid.HitTest(pt.X, pt.Y);
            if (hit.ColumnIndex >= 0) _menuColumnIndex = hit.ColumnIndex;

            if (_menuColumnIndex > 0)
            {
                DataGridViewColumn col = _grid.Columns[_menuColumnIndex];
                string header = col.HeaderText ?? "";
                ToolStripMenuItem hide = new ToolStripMenuItem("隐藏此列「" + header + "」");
                hide.Click += delegate { HideDataColumn(col); };
                _columnMenu.Items.Add(hide);
                ToolStripMenuItem fit = new ToolStripMenuItem("列宽自适应");
                fit.Click += delegate
                {
                    int idx = col.Index;
                    try { _grid.AutoResizeColumn(idx, DataGridViewAutoSizeColumnMode.DisplayedCells); } catch { }
                    ScheduleColumnLayoutSave();
                };
                _columnMenu.Items.Add(fit);
                _columnMenu.Items.Add(new ToolStripSeparator());
            }
            ToolStripMenuItem settings = new ToolStripMenuItem("显示 / 隐藏列…");
            settings.Click += new EventHandler(OnColumnSettingsClick);
            _columnMenu.Items.Add(settings);
            if (CountHiddenDataColumns() > 0)
            {
                ToolStripMenuItem showAll = new ToolStripMenuItem("显示全部列");
                showAll.Click += delegate { ShowAllDataColumns(); };
                _columnMenu.Items.Add(showAll);
            }
        }

        private void OnGridSelectionChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            SchedulePreview();
        }

        private void OnGridCurrentCellChanged(object sender, EventArgs e)
        {
            if (_suppressEvents || _grid == null) return;
            int rowIndex = _grid.CurrentRow == null ? -1 : _grid.CurrentRow.Index;
            if (rowIndex != _lastWarningRowIndex)
            {
                int old = _lastWarningRowIndex;
                _lastWarningRowIndex = rowIndex;
                try { if (old >= 0 && old < _grid.RowCount) _grid.InvalidateRow(old); } catch { }
                try { if (rowIndex >= 0 && rowIndex < _grid.RowCount) _grid.InvalidateRow(rowIndex); } catch { }
            }
            UpdatePreviewCopiesLabel();
        }

        private void OnGridCellMouseDown(object sender, DataGridViewCellMouseEventArgs e)
        {
            // Right-click could be used for future context actions; nothing here.
        }

        private void OnSelectAllClick(object sender, EventArgs e)
        {
            if (_data == null || _loadingExcel || _printing || !_multiSelectMode) return;
            for (int i = 0; i < _visibleRows.Count; i++)
            {
                _data.Rows[_visibleRows[i]].Checked = true;
            }
            if (_visibleRows.Count > 0) _lastCheckedDataIndex = _visibleRows[_visibleRows.Count - 1];
            _grid.Invalidate();
            UpdatePreviewCopiesLabel();
            UpdateSelectedCount();
        }

        private void OnSelectNoneClick(object sender, EventArgs e)
        {
            if (_data == null || _loadingExcel || _printing || !_multiSelectMode) return;
            ClearAllCheckedRows();
        }

        private int FindLastCheckedDataIndex()
        {
            if (_data == null) return -1;
            for (int i = _data.Rows.Count - 1; i >= 0; i--)
            {
                RowData row = _data.Rows[i];
                if (row != null && row.Checked) return i;
            }
            return -1;
        }

        private void KeepOnlyLastCheckedRow()
        {
            if (_data == null)
            {
                _lastCheckedDataIndex = -1;
                return;
            }
            int keep = _lastCheckedDataIndex;
            if (keep < 0 || keep >= _data.Rows.Count || _data.Rows[keep] == null || !_data.Rows[keep].Checked)
            {
                keep = FindLastCheckedDataIndex();
            }
            for (int i = 0; i < _data.Rows.Count; i++)
            {
                RowData row = _data.Rows[i];
                if (row == null) continue;
                row.Checked = i == keep;
            }
            _lastCheckedDataIndex = keep;
        }

        private void ClearAllCheckedRows()
        {
            if (_data != null)
            {
                for (int i = 0; i < _data.Rows.Count; i++)
                {
                    RowData row = _data.Rows[i];
                    if (row != null) row.Checked = false;
                }
            }
            _lastCheckedDataIndex = -1;
            if (_grid != null) _grid.Invalidate();
            UpdatePreviewCopiesLabel();
            UpdateSelectedCount();
        }

        private void OnSettingsClick(object sender, EventArgs e)
        {
            if (_loadingExcel || _openingTemplate || _printing || _printerDefaultsLoading) return;
            int popupIndex = _popupPolicy == PrintPopupPolicy.None ? 0 :
                             (_popupPolicy == PrintPopupPolicy.Confirm ? 1 : 2);
            using (SettingsForm f = new SettingsForm(_multiSelectMode, popupIndex, _showDefaultCopiesSetting))
            {
                if (f.ShowDialog(this) != DialogResult.OK) return;
                ApplySelectionMode(f.MultiSelect, false);
                _popupPolicy = f.PopupIndex == 0 ? PrintPopupPolicy.None :
                               (f.PopupIndex == 1 ? PrintPopupPolicy.Confirm : PrintPopupPolicy.All);
                _settings.PrintPopupMode = PopupPolicySetting(_popupPolicy);
                bool showChanged = f.ShowDefaultCopiesSetting != _showDefaultCopiesSetting;
                _showDefaultCopiesSetting = f.ShowDefaultCopiesSetting;
                _settings.ShowDefaultCopiesSetting = _showDefaultCopiesSetting;
                if (showChanged) ApplyDefaultCopiesVisibility();
                SaveSettings();
                RefreshControlStates();
            }
        }

        private void ApplySelectionMode(bool multi, bool save)
        {
            if (multi == _multiSelectMode)
            {
                _settings.SelectionMode = multi ? "Multi" : "Single";
                if (save) SaveSettings();
                RefreshControlStates();
                return;
            }
            _multiSelectMode = multi;
            _settings.SelectionMode = multi ? "Multi" : "Single";
            if (!multi)
            {
                if (_data != null)
                {
                    KeepOnlyLastCheckedRow();
                    if (_grid != null) _grid.Invalidate();
                    UpdatePreviewCopiesLabel();
                    UpdateSelectedCount();
                }
                else
                {
                    _lastCheckedDataIndex = -1;
                }
            }
            if (save) SaveSettings();
            RefreshControlStates();
        }

        private static PrintPopupPolicy ParsePopupPolicy(string value)
        {
            if (string.Equals(value, "None", StringComparison.OrdinalIgnoreCase)) return PrintPopupPolicy.None;
            if (string.Equals(value, "Confirm", StringComparison.OrdinalIgnoreCase)) return PrintPopupPolicy.Confirm;
            return PrintPopupPolicy.All;
        }

        private static string PopupPolicySetting(PrintPopupPolicy policy)
        {
            if (policy == PrintPopupPolicy.None) return "None";
            if (policy == PrintPopupPolicy.Confirm) return "Confirm";
            return "All";
        }

        private void UpdateSelectedCount()
        {
            int c = 0;
            if (_data != null)
            {
                for (int i = 0; i < _data.Rows.Count; i++)
                {
                    if (_data.Rows[i].Checked) c++;
                }
            }
            _selectedCount = c;
            UpdateFilterSummary();
            _btnPrint.Text = "打印勾选 (" + c.ToString("N0", CultureInfo.InvariantCulture) + ")";
            UpdatePrintOverview();
            RefreshControlStates();
        }

        private void UpdateFilterSummary()
        {
            if (_lblCount == null) return;
            string selected = "已选 " + _selectedCount.ToString("N0", CultureInfo.InvariantCulture) + " 行";
            string stats = _data == null
                ? "未加载数据"
                : "显示 " + _visibleRows.Count.ToString("N0", CultureInfo.InvariantCulture) + " / 共 " +
                  _data.Rows.Count.ToString("N0", CultureInfo.InvariantCulture) + " 行";
            _lblCount.Text = selected + " · " + stats;
        }

        // ============================================================
        // template / mapping
        // ============================================================

        private void OnTemplateSelectionCommitted(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            string path = (_cmbTemplate.SelectedItem ?? "").ToString();
            if (!string.IsNullOrEmpty(path)) OpenTemplateAsync(path);
        }

        private void OnTemplateKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                string path = (_cmbTemplate.Text ?? "").Trim().Trim('"');
                if (path.Length > 0) OpenTemplateAsync(path);
            }
        }

        private void OnBrowseTemplateClick(object sender, EventArgs e)
        {
            if (_openingTemplate || _printing) return;
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "选择 BarTender 标签模板";
                dlg.Filter = "BarTender 模板 (*.btw)|*.btw|所有文件 (*.*)|*.*";
                dlg.CheckFileExists = true;
                dlg.Multiselect = false;
                string dir = "";
                try
                {
                    if (!string.IsNullOrEmpty(_templatePath)) dir = Path.GetDirectoryName(_templatePath);
                    else if (!string.IsNullOrEmpty(_settings.TemplatePath)) dir = Path.GetDirectoryName(_settings.TemplatePath);
                }
                catch { }
                if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir)) dlg.InitialDirectory = dir;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                OpenTemplateAsync(dlg.FileName);
            }
        }

        private void OpenTemplateAsync(string path)
        {
            if (_openingTemplate || _printing) return;
            path = (path ?? "").Trim().Trim('"');
            if (path.Length == 0) return;
            if (!File.Exists(path))
            {
                Localization.ShowMessageBox(this, "模板文件不存在：\r\n" + path, "选择模板", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            _openingTemplate = true;
            _templateExternallyOpened = false;
            _lastTemplateError = "";
            _templateLoadVersion++;
            int version = _templateLoadVersion;
            _templatePath = path;
            _loadedTemplate = "";
            _loadedPrinter = "";
            _templateFields.Clear();
            _unusedTemplateFields.Clear();
            _cmbTemplate.Text = path;
            _suppressEvents = true;
            if (!_cmbTemplate.Items.Contains(path)) _cmbTemplate.Items.Insert(0, path);
            _suppressEvents = false;
            _lblMapping.Text = "字段映射：正在读取模板…";
            SetStatus("正在打开模板…");
            ApplyBusyUi();

            string printer = _cmbPrinter.SelectedItem == null ? "" : _cmbPrinter.SelectedItem.ToString();
            BackgroundWorker w = new BackgroundWorker();
            w.DoWork += delegate(object s, DoWorkEventArgs e)
            {
                TemplateLoadResult r = new TemplateLoadResult();
                r.Path = path;
                r.Printer = printer;
                try
                {
                    r.Fields = _bridge.Open(path, printer);
                }
                catch (Exception ex)
                {
                    r.Error = ex;
                }
                e.Result = r;
            };
            w.RunWorkerCompleted += delegate(object s, RunWorkerCompletedEventArgs e)
            {
                _openingTemplate = false;
                if (_closing || this.IsDisposed) return;
                if (e.Error != null)
                {
                    _lastTemplateError = e.Error.Message;
                    _templateFields.Clear();
                    _unusedTemplateFields.Clear();
                    UpdateMappingLabel();
                    ApplyBusyUi();
                    SetStatus("打开模板失败");
                    Localization.ShowMessageBox(this, "打开模板失败：\r\n" + FormatPreviewError(e.Error.Message, path), "选择模板", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    SchedulePreview();
                    return;
                }
                TemplateLoadResult r = e.Result as TemplateLoadResult;
                if (r == null) { ApplyBusyUi(); return; }
                if (version != _templateLoadVersion) { ApplyBusyUi(); return; }
                if (r.Error != null)
                {
                    _lastTemplateError = r.Error.Message;
                    _templateFields.Clear();
                    _unusedTemplateFields.Clear();
                    UpdateMappingLabel();
                    ApplyBusyUi();
                    SetStatus("打开模板失败");
                    Localization.ShowMessageBox(this, "打开模板失败：\r\n" + FormatPreviewError(r.Error.Message, path), "选择模板", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    SchedulePreview();
                    return;
                }

                _loadedTemplate = r.Path;
                _loadedPrinter = r.Printer;
                _lastTemplateError = "";
                _settings.TemplatePath = r.Path;
                _settings.AddRecentTemplate(r.Path);
                _suppressEvents = true;
                _cmbTemplate.Text = r.Path;
                try
                {
                    _cmbTemplate.SelectionStart = _cmbTemplate.Text.Length;
                    _cmbTemplate.SelectionLength = 0;
                }
                catch { }
                if (!_cmbTemplate.Items.Contains(r.Path)) _cmbTemplate.Items.Insert(0, r.Path);
                _suppressEvents = false;

                _templateFields.Clear();
                _unusedTemplateFields.Clear();
                if (r.Fields != null)
                {
                    for (int i = 0; i < r.Fields.Count; i++)
                    {
                        string fieldName = r.Fields[i].Name;
                        if (!string.IsNullOrEmpty(fieldName))
                        {
                            _templateFields.Add(fieldName);
                            if (!r.Fields[i].Used) _unusedTemplateFields.Add(fieldName);
                        }
                    }
                }
                ApplyAutoMapping();
                UpdateMappingLabel();
                SaveSettings();
                ApplyBusyUi();
                SetStatus("模板已打开：" + Path.GetFileName(r.Path));
                SchedulePreview();
            };
            w.RunWorkerAsync();
            ApplyBusyUi();
        }

        private void ApplyAutoMapping()
        {
            if (string.IsNullOrEmpty(_templatePath) || _templateFields.Count == 0) return;
            Dictionary<string, string> map = _settings.GetMapping(_templatePath);
            bool changed = false;
            for (int i = 0; i < _templateFields.Count; i++)
            {
                string field = _templateFields[i];
                string existing;
                if (!map.TryGetValue(field, out existing) || string.IsNullOrEmpty(existing))
                {
                    int idx = FindColumnIndexForName(field);
                    if (idx >= 0)
                    {
                        map[field] = _data.Columns[idx];
                        changed = true;
                    }
                }
            }
            if (changed) SaveSettings();
        }

        private void UpdateMappingLabel()
        {
            RebuildRequiredSourceColumns();
            if (_grid != null && _data != null)
            {
                try { _grid.Invalidate(); } catch { }
            }
            if (string.IsNullOrEmpty(_templatePath) || _loadedTemplate != _templatePath)
            {
                if (_templateExternallyOpened && string.IsNullOrEmpty(_loadedTemplate))
                {
                _lblMapping.Text = "字段映射：模板已在外部打开，点击模板旁的 ↻ 重新读取";
                    _lblMapping.ForeColor = Color.FromArgb(190, 110, 30);
                }
                else if (!string.IsNullOrEmpty(_lastTemplateError) && !string.IsNullOrEmpty(_templatePath))
                {
                    _lblMapping.Text = "字段映射：模板打开失败";
                    _lblMapping.ForeColor = Color.FromArgb(190, 55, 45);
                }
                else
                {
                    _lblMapping.Text = _templateFields.Count > 0 ? "字段映射：正在打开…" : "字段映射：未选择模板";
                    _lblMapping.ForeColor = GrayText;
                }
                RefreshControlStates();
                return;
            }
            _lblMapping.ForeColor = GrayText;
            if (_templateFields.Count == 0)
            {
                _lblMapping.Text = "字段映射：模板没有命名字段（按模板默认值打印）";
                RefreshControlStates();
                return;
            }
            Dictionary<string, string> map = _settings.GetMapping(_templatePath);
            int valid = 0;
            int required = 0;
            int unused = 0;
            for (int i = 0; i < _templateFields.Count; i++)
            {
                string field = _templateFields[i];
                if (_unusedTemplateFields.Contains(field))
                {
                    unused++;
                    continue;
                }
                required++;
                string col;
                int idx;
                if (map.TryGetValue(field, out col) && !string.IsNullOrEmpty(col) &&
                    _columnIndex.TryGetValue(col, out idx))
                {
                    valid++;
                }
            }
            if (required == 0)
            {
                _lblMapping.Text = unused > 0
                    ? "字段映射：模板字段均未使用（" + unused + " 个）"
                    : "字段映射：未找到需要映射的字段";
            }
            else
            {
                _lblMapping.Text = "字段映射：" + valid + " / " + required + " 已匹配" +
                    (unused > 0 ? "（" + unused + " 个未使用）" : "");
            }
            _lblMapping.ForeColor = (required == 0 || valid == required) ? GrayText : Color.FromArgb(190, 110, 30);
            RefreshControlStates();
        }

        private void RebuildRequiredSourceColumns()
        {
            _requiredSourceColumns.Clear();
            if (_data == null || _data.Columns == null || _templateFields.Count == 0 ||
                string.IsNullOrEmpty(_templatePath))
            {
                return;
            }
            Dictionary<string, string> map = _settings.GetMapping(_templatePath);
            for (int i = 0; i < _templateFields.Count; i++)
            {
                string field = _templateFields[i];
                if (_unusedTemplateFields.Contains(field)) continue;
                string colName;
                int ci;
                if (map.TryGetValue(field, out colName) && !string.IsNullOrEmpty(colName) &&
                    _columnIndex.TryGetValue(colName, out ci))
                {
                    _requiredSourceColumns.Add(ci);
                }
            }
        }

        private bool IsMissingRequiredSourceCell(RowData row, int columnIndex)
        {
            if (row == null || columnIndex < 0 || !_requiredSourceColumns.Contains(columnIndex)) return false;
            string value = (row.Values != null && columnIndex < row.Values.Length) ? (row.Values[columnIndex] ?? "") : "";
            return string.IsNullOrWhiteSpace(value);
        }

        private void OnMappingClick(object sender, EventArgs e)
        {
            if (_templateFields.Count == 0)
            {
                Localization.ShowMessageBox(this, "请先选择并打开标签模板。", "字段映射", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string[] cols = _data == null ? new string[0] : _data.Columns;
            Dictionary<string, string> current = _settings.GetMapping(_templatePath);
            using (MappingForm f = new MappingForm(_templateFields, cols, current, _unusedTemplateFields))
            {
                if (f.ShowDialog(this) == DialogResult.OK)
                {
                    _settings.Mappings[_templatePath] = f.Mapping;
                    SaveSettings();
                    UpdateMappingLabel();
                    SchedulePreview();
                }
            }
        }

        private void OnMappingDetailClick(object sender, EventArgs e)
        {
            if (_templateFields.Count == 0)
            {
                Localization.ShowMessageBox(this, "请先选择并打开标签模板；当前模板没有命名字段。", "字段映射明细",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string[] cols = _data == null ? new string[0] : _data.Columns;
            Dictionary<string, string> current = _settings.GetMapping(_templatePath);
            using (MappingDetailForm f = new MappingDetailForm(_templatePath, _templateFields, current, cols, _unusedTemplateFields))
            {
                f.ShowDialog(this);
            }
        }

        private void OnPrinterChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            if (_cmbPrinter.SelectedItem != null)
            {
                _settings.PrinterName = _cmbPrinter.SelectedItem.ToString();
                SaveSettings();
            }
            _currentPrinterIsZebra = false;
            RefreshPrinterStatusAsync();
            RefreshPrinterDefaultsAsync();
            if (!string.IsNullOrEmpty(_loadedTemplate)) SchedulePreview();
        }

        private int? GetSelectedSpeed()
        {
            if (_cmbSpeed == null || _cmbSpeed.SelectedIndex <= 0) return null;
            string text = Convert.ToString(_cmbSpeed.SelectedItem);
            int space = text.IndexOf(' ');
            if (space > 0) text = text.Substring(0, space);
            int v;
            if (int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out v)) return v;
            return null;
        }

        private int? GetSelectedDensity()
        {
            if (_cmbDensity == null || _cmbDensity.SelectedIndex <= 0) return null;
            int v;
            if (int.TryParse(Convert.ToString(_cmbDensity.SelectedItem), NumberStyles.Integer, CultureInfo.InvariantCulture, out v)) return v;
            return null;
        }

        private void SelectSpeedValue(int? value)
        {
            if (_cmbSpeed == null) return;
            bool old = _suppressEvents;
            _suppressEvents = true;
            try
            {
                if (!value.HasValue)
                {
                    _cmbSpeed.SelectedIndex = 0;
                    return;
                }
                string want = value.Value.ToString(CultureInfo.InvariantCulture) + " ips";
                int idx = _cmbSpeed.Items.IndexOf(want);
                if (idx < 0)
                {
                    _cmbSpeed.Items.Add(want);
                    idx = _cmbSpeed.Items.Count - 1;
                }
                _cmbSpeed.SelectedIndex = idx;
            }
            finally
            {
                _suppressEvents = old;
            }
        }

        private void SelectDensityValue(int? value)
        {
            if (_cmbDensity == null) return;
            bool old = _suppressEvents;
            _suppressEvents = true;
            try
            {
                if (!value.HasValue)
                {
                    _cmbDensity.SelectedIndex = 0;
                    return;
                }
                string want = value.Value.ToString(CultureInfo.InvariantCulture);
                int idx = _cmbDensity.Items.IndexOf(want);
                if (idx < 0)
                {
                    _cmbDensity.Items.Add(want);
                    idx = _cmbDensity.Items.Count - 1;
                }
                _cmbDensity.SelectedIndex = idx;
            }
            finally
            {
                _suppressEvents = old;
            }
        }

        private void SyncSpeedDensitySettings()
        {
            int? speed = GetSelectedSpeed();
            int? density = GetSelectedDensity();
            _settings.PrintSpeed = speed.HasValue ? speed.Value.ToString(CultureInfo.InvariantCulture) : "";
            _settings.PrintDensity = density.HasValue ? density.Value.ToString(CultureInfo.InvariantCulture) : "";
        }

        private void OnSpeedChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            SyncSpeedDensitySettings();
            SaveSettings();
            if (_currentPrinterIsZebra)
            {
                SetStatus("打印速度已选择：" + (_cmbSpeed.SelectedItem == null ? "默认" : _cmbSpeed.SelectedItem.ToString()));
            }
        }

        private void OnDensityChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            SyncSpeedDensitySettings();
            SaveSettings();
            if (_currentPrinterIsZebra)
            {
                SetStatus("打印浓度已选择：" + (_cmbDensity.SelectedItem == null ? "默认" : _cmbDensity.SelectedItem.ToString()));
            }
        }

        /// <summary>
        /// Queries the selected Zebra printer for its current print speed and
        /// darkness. The network query runs in the background; if the printer
        /// cannot be reached, the last known values for that printer are used.
        /// </summary>
        private void RefreshPrinterDefaultsAsync()
        {
            if (_closing) return;
            int version = ++_printerDefaultsVersion;
            string printer = _cmbPrinter.SelectedItem == null ? "" : _cmbPrinter.SelectedItem.ToString();
            _printerDefaultSpeed = null;
            _printerDefaultDensity = null;
            _currentPrinterIsZebra = false;
            if (string.IsNullOrEmpty(printer))
            {
                _printerDefaultsLoading = false;
                SelectSpeedValue(null);
                SelectDensityValue(null);
                SyncSpeedDensitySettings();
                ApplyBusyUi();
                return;
            }

            PrinterDefaults cached = null;
            try { _settings.PrinterDefaults.TryGetValue(printer, out cached); } catch { }
            SelectSpeedValue(cached == null ? null : cached.Speed);
            SelectDensityValue(cached == null ? null : cached.Density);
            SyncSpeedDensitySettings();
            _printerDefaultsLoading = true;
            ApplyBusyUi();
            SetStatus("正在读取打印机默认速度/浓度…");

            BackgroundWorker w = new BackgroundWorker();
            w.DoWork += delegate(object s, DoWorkEventArgs e)
            {
                ZebraReadResult r;
                try { r = ZebraPrinter.ReadDefaults(printer); }
                catch (Exception ex)
                {
                    r = new ZebraReadResult();
                    r.IsZebra = ZebraPrinter.IsZebraPrinter(printer);
                    r.Error = ex.Message;
                }
                e.Result = r;
            };
            w.RunWorkerCompleted += delegate(object s, RunWorkerCompletedEventArgs e)
            {
                if (version != _printerDefaultsVersion) return;
                if (_closing || this.IsDisposed) return;
                _printerDefaultsLoading = false;
                ZebraReadResult r = e.Result as ZebraReadResult;
                if (r == null) { r = new ZebraReadResult(); r.Error = "没有读取结果"; }
                _currentPrinterIsZebra = r.IsZebra;
                if (r.IsZebra)
                {
                    if (r.Speed.HasValue)
                    {
                        _printerDefaultSpeed = r.Speed;
                        PrinterDefaults pd = _settings.GetPrinterDefaults(printer);
                        pd.Speed = r.Speed;
                    }
                    if (r.Density.HasValue)
                    {
                        _printerDefaultDensity = r.Density;
                        PrinterDefaults pd2 = _settings.GetPrinterDefaults(printer);
                        pd2.Density = r.Density;
                    }
                    int? showSpeed = r.Speed.HasValue ? r.Speed : (cached == null ? (int?)null : cached.Speed);
                    int? showDensity = r.Density.HasValue ? r.Density : (cached == null ? (int?)null : cached.Density);
                    SelectSpeedValue(showSpeed);
                    SelectDensityValue(showDensity);
                    SyncSpeedDensitySettings();
                    if (r.Speed.HasValue || r.Density.HasValue) SaveSettings();
                    if (r.Speed.HasValue || r.Density.HasValue)
                    {
                        string msg = "已读取打印机默认：";
                        if (r.Speed.HasValue) msg += "速度 " + r.Speed.Value + " ips";
                        if (r.Speed.HasValue && r.Density.HasValue) msg += "，";
                        if (r.Density.HasValue) msg += "浓度 " + r.Density.Value;
                        SetStatus(msg);
                    }
                    else
                    {
                        SetStatus("未能自动读取打印机默认速度/浓度，可手工选择。");
                    }
                }
                else
                {
                    SelectSpeedValue(null);
                    SelectDensityValue(null);
                    SyncSpeedDensitySettings();
                    SetStatus("当前打印机不是 Zebra，速度/浓度不适用。");
                }
                ApplyBusyUi();
            };
            w.RunWorkerAsync();
        }

        private void OnDefaultCopiesChanged(object sender, EventArgs e)
        {
            if (_suppressEvents) return;
            int v = _numDefaultCopies == null ? _settings.DefaultCopies : (int)_numDefaultCopies.Value;
            if (v < 1) v = 1;
            // The default value is intentionally not persisted; startup always starts at 1.
            if (_grid != null && _printCountCol >= 0) _grid.InvalidateColumn(_printCountCol + 1);
            UpdatePreviewCopiesLabel();
            SetStatus("默认打印份数已改为 " + v + " 份；仅已勾选且列表份数为空/无效的行使用此份数。");
        }

        private void OnDefaultCopiesToggleClick(object sender, EventArgs e)
        {
            if (_printing) return;
            SetDefaultCopiesEnabled(!_defaultCopiesEnabled, true);
        }

        private void SetDefaultCopiesEnabled(bool enabled, bool save)
        {
            _defaultCopiesEnabled = enabled;
            _settings.DefaultCopiesEnabled = enabled;
            if (_btnDefaultCopiesToggle != null)
            {
                _btnDefaultCopiesToggle.Text = enabled ? "已启用（点击停用）" : "已停用（点击启用）";
            }
            if (_lblDefaultCopiesHint != null)
            {
                _lblDefaultCopiesHint.Text = enabled
                    ? "已勾选且为空/无效时使用"
                    : "已停用：空/无效时按 1 张";
            }
            if (save) SaveSettings();
            RefreshControlStates();
            if (_grid != null)
            {
                if (_printCountCol >= 0) _grid.InvalidateColumn(_printCountCol + 1);
                else _grid.Invalidate();
            }
            UpdatePreviewCopiesLabel();
            SetStatus(enabled
                ? "已启用左上角默认份数；仅已勾选且列表份数为空/无效的行使用。"
                : "已停用左上角默认份数；空白/无效份数的勾选行将按 1 张打印。");
        }

        private void ApplyDefaultCopiesVisibility()
        {
            bool show = _showDefaultCopiesSetting;
            if (_lblDefaultCopies != null) _lblDefaultCopies.Visible = show;
            if (_defaultCopiesControl != null) _defaultCopiesControl.Visible = show;
        }

        private bool ConfirmDiscardTempEdits(string action)
        {
            if (!_hasTempEdits) return true;
            string text = "表格中有临时修改，尚未写回 Excel。\r\n\r\n" +
                          action + "会丢弃这些临时修改。\r\n是否继续？";
            return Localization.ShowMessageBox(this, text, "临时修改将被丢弃", MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.Yes;
        }

        private static bool IsSharingViolation(Exception ex)
        {
            if (ex == null) return false;
            int code = ex.HResult & 0xFFFF;
            return code == 0x20 || code == 0x21;
        }

        private static string GetExcelLockMessage(string path)
        {
            try
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None))
                {
                    return null;
                }
            }
            catch (IOException ex)
            {
                if (IsSharingViolation(ex) ||
                    ContainsAny(ex.Message, "being used", "正在使用", "sharing violation", "另一个进程"))
                {
                    return "Excel 文件正在被 Excel/WPS 占用，请关闭 Excel 后重试。";
                }
                return "无法读取 Excel 文件：\r\n" + ex.Message + "\r\n请关闭 Excel 后重试，或检查文件是否损坏。";
            }
            catch (UnauthorizedAccessException ex)
            {
                return "无法读取 Excel 文件：\r\n" + ex.Message + "\r\n请检查文件权限，或关闭 Excel 后重试。";
            }
            catch (Exception ex)
            {
                return "无法读取 Excel 文件：" + ex.Message;
            }
        }

        private static string GetExcelReadCheckMessage(string path)
        {
            try
            {
                using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    return null;
                }
            }
            catch (Exception ex)
            {
                if (IsSharingViolation(ex)) return "Excel 文件当前不可读或被其他程序独占占用，请关闭 Excel 后重试。";
                return "Excel 文件不可读：" + ex.Message;
            }
        }

        private void OnOpenExcelExternalClick(object sender, EventArgs e)
        {
            if (_loadingExcel || _printing || _openingTemplate) return;
            string path = _settings.ExcelPath;
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                Localization.ShowMessageBox(this, "请先选择一个存在的 Excel 文件。", "打开 Excel", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = path;
                psi.UseShellExecute = true;
                Process.Start(psi);
                SetStatus("已用 Excel/WPS 打开文件；修改保存后请点击右侧的重新读取按钮。");
            }
            catch (Exception ex)
            {
                Localization.ShowMessageBox(this, "无法打开 Excel 文件：\r\n" + ex.Message, "打开 Excel", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void OnReloadExcelClick(object sender, EventArgs e)
        {
            if (_loadingExcel || _printing || _openingTemplate) return;
            string path = _settings.ExcelPath;
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                Localization.ShowMessageBox(this, "请先选择一个存在的 Excel 文件。", "重新读取 Excel", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (!ConfirmDiscardTempEdits("重新读取 Excel")) return;
            string sheet = _data == null ? null : _data.SheetName;
            LoadExcelAsync(path, sheet, true, true);
        }

        private void OnOpenTemplateExternalClick(object sender, EventArgs e)
        {
            if (_openingTemplate || _printing) return;
            string path = !string.IsNullOrEmpty(_templatePath) ? _templatePath : (_cmbTemplate.Text ?? "").Trim().Trim('"');
            if (string.IsNullOrEmpty(path) || !File.Exists(path))
            {
                Localization.ShowMessageBox(this, "请先选择一个存在的 .btw 模板。", "打开模板编辑", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            _openingTemplate = true;
            ApplyBusyUi();
            SetStatus("正在准备打开模板编辑器…");
            BackgroundWorker w = new BackgroundWorker();
            w.DoWork += delegate(object s, DoWorkEventArgs ev)
            {
            try { SchemeAutomation.Shutdown(); } catch (Exception ex) { AppPaths.Log("Shutdown manager bridge error: " + ex.Message); }
            try { _bridge.Shutdown(); } catch (Exception ex) { AppPaths.Log("Shutdown bridge error: " + ex.Message); }
            };
            w.RunWorkerCompleted += delegate(object s, RunWorkerCompletedEventArgs ev)
            {
                _openingTemplate = false;
                if (_closing || this.IsDisposed) return;
                _loadedTemplate = "";
                _loadedPrinter = "";
                _templateFields.Clear();
                _unusedTemplateFields.Clear();
                _templateExternallyOpened = true;
                _lastTemplateError = "";
                UpdateMappingLabel();
                bool launched = OpenTemplateInDesigner(path);
                if (launched)
                {
                ShowPlaceholder("模板已在 BarTender 中打开，保存后点击模板旁的 ↻ 刷新按钮重新读取。");
                SetStatus("已打开模板编辑器；保存后点击模板旁的 ↻ 刷新按钮重新读取。");
                }
                else
                {
                    ShowPlaceholder("未能打开 BarTender 模板编辑器，请检查 BarTender 是否已安装。");
                    SetStatus("打开模板编辑器失败");
                    Localization.ShowMessageBox(this, "无法打开 BarTender 模板编辑器。\r\n请确认本机已安装 BarTender，且 .btw 文件已关联到 BarTender。",
                        "打开模板编辑", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                ApplyBusyUi();
            };
            w.RunWorkerAsync();
            ApplyBusyUi();
        }

        private bool OpenTemplateInDesigner(string path)
        {
            try
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = path;
                psi.UseShellExecute = true;
                Process.Start(psi);
                return true;
            }
            catch { }
            try
            {
                string dir = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86);
                string exe = Path.Combine(dir, @"Seagull\BarTender Suite\bartend.exe");
                if (File.Exists(exe))
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = exe;
                    psi.Arguments = "\"" + path + "\"";
                    psi.UseShellExecute = false;
                    Process.Start(psi);
                    return true;
                }
            }
            catch { }
            return false;
        }

        private void OnHelpClick(object sender, EventArgs e)
        {
            using (HelpForm f = new HelpForm())
            {
                f.ShowDialog(this);
            }
        }

        private void OnZoomInClick(object sender, EventArgs e)
        {
            StepZoom(1);
        }

        private void OnZoomOutClick(object sender, EventArgs e)
        {
            StepZoom(-1);
        }

        private void OnZoomFitClick(object sender, EventArgs e)
        {
            _zoomMode = "Fit";
            _settings.ZoomMode = _zoomMode;
            SaveSettings();
            ApplyZoom();
        }

        private void UpdateZoomAspectButton()
        {
            if (_btnZoomAspect == null) return;
            _btnZoomAspect.Visible = _floatPreviewOn;
            _btnZoomAspect.Enabled = _floatPreviewOn && !_printing && _previewImage != null;
        }

        private void OnZoomAspectClick(object sender, EventArgs e)
        {
            if (!_floatPreviewOn || _floatingPreviewForm == null || _previewImage == null) return;
            Form f = _floatingPreviewForm;
            if (f.IsDisposed) return;
            try
            {
                int overheadW = (f.ClientSize.Width - _previewArea.ClientSize.Width) + _previewArea.Padding.Left + _previewArea.Padding.Right;
                int overheadH = (f.ClientSize.Height - _previewArea.ClientSize.Height) + _previewArea.Padding.Top + _previewArea.Padding.Bottom;
                overheadH += 30 + 40; // header row + zoom bar
                double ratio = (double)_previewImage.Width / Math.Max(1, _previewImage.Height);
                Rectangle wa = Screen.FromControl(f).WorkingArea;
                int minPanelW = Math.Max(80, f.MinimumSize.Width - overheadW);
                int minPanelH = Math.Max(80, f.MinimumSize.Height - overheadH);
                int maxPanelW = Math.Max(minPanelW, wa.Width - 30 - overheadW);
                int maxPanelH = Math.Max(minPanelH, wa.Height - 30 - overheadH);
                int panelW = Math.Max(120, _previewArea.ClientSize.Width - _previewArea.Padding.Horizontal);
                int panelH = (int)Math.Round(panelW / ratio);
                if (panelH < minPanelH) { panelH = minPanelH; panelW = (int)Math.Round(panelH * ratio); }
                if (panelH > maxPanelH) { panelH = maxPanelH; panelW = (int)Math.Round(panelH * ratio); }
                if (panelW < minPanelW) { panelW = minPanelW; panelH = (int)Math.Round(panelW / ratio); }
                if (panelW > maxPanelW) { panelW = maxPanelW; panelH = (int)Math.Round(panelW / ratio); }
                panelH = Math.Max(80, Math.Min(maxPanelH, panelH));
                panelW = Math.Max(80, Math.Min(maxPanelW, panelW));
                f.Size = new Size(panelW + overheadW, panelH + overheadH);
                _zoomMode = "Aspect";
                _settings.ZoomMode = "Fit"; // docked sessions keep normal fit; cover mode is floating-only
                SaveSettings();
                f.PerformLayout();
                _previewArea.PerformLayout();
                _previewPanel.PerformLayout();
                ApplyZoom();
            }
            catch { }
        }

        private void StepZoom(int direction)
        {
            if (_previewImage == null) return;
            string[] steps = new string[] { "0.5", "0.75", "1", "1.25", "1.5", "2", "2.5", "3" };
            int idx = -1;
            if (_zoomMode != "Fit") idx = Array.IndexOf(steps, _zoomMode);
            string target;
            if (idx >= 0)
            {
                int next = idx + direction;
                if (next < 0) next = 0;
                if (next >= steps.Length) next = steps.Length - 1;
                target = steps[next];
            }
            else
            {
                target = direction > 0 ? "1" : "0.75";
            }
            if (target == _zoomMode) return;
            _zoomMode = target;
            _settings.ZoomMode = _zoomMode;
            SaveSettings();
            ApplyZoom();
        }

        private void OnRefreshPreviewClick(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(_templatePath)) return;
            if (_openingTemplate || _printing || _loadingExcel) return;
            OpenTemplateAsync(_templatePath);
        }

        private void OnReloadTemplateClick(object sender, EventArgs e)
        {
            if (_openingTemplate || _printing) return;
            string path = _templatePath;
            if (string.IsNullOrEmpty(path)) path = (_cmbTemplate.Text ?? "").Trim().Trim('"');
            if (path.Length == 0)
            {
                Localization.ShowMessageBox(this, "请先选择标签模板。", "刷新模板", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (!File.Exists(path))
            {
                Localization.ShowMessageBox(this, "模板文件不存在或已被移动：\r\n" + path, "刷新模板", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            SetStatus("正在重新读取模板…");
            OpenTemplateAsync(path);
        }

        // ============================================================
        // preview
        // ============================================================

        private void SchedulePreview()
        {
            if (_printing)
            {
                _previewPending = true;
                return;
            }
            _previewHoldAfterPrint = false;
            UpdatePreviewCopiesLabel();
            _previewRequested++;
            if (_previewTimer == null) return;
            _previewTimer.Stop();
            _previewTimer.Start();
        }

        private void OnPreviewTimerTick(object sender, EventArgs e)
        {
            _previewTimer.Stop();
            TryStartPreview();
        }

        private bool CanPreviewNow(out string reason)
        {
            reason = "";
            if (_data == null || _data.Rows.Count == 0)
            {
                reason = "请先打开 Excel 并选中一行数据";
                return false;
            }
            if (string.IsNullOrEmpty(_templatePath))
            {
                reason = "请先选择标签模板";
                return false;
            }
            if (_openingTemplate)
            {
                reason = "正在读取模板…";
                return false;
            }
            if (string.IsNullOrEmpty(_loadedTemplate) || _loadedTemplate != _templatePath)
            {
                if (_templateExternallyOpened)
                {
                reason = "模板已在 BarTender 中打开，保存后点击模板旁的 ↻ 刷新按钮重新读取";
                }
                else if (!string.IsNullOrEmpty(_lastTemplateError))
                {
                    reason = "模板打开失败：\r\n" + FormatPreviewError(_lastTemplateError, _templatePath);
                }
                else
                {
                    reason = "模板尚未打开，或打开失败";
                }
                return false;
            }
            if (_grid.CurrentRow == null || _grid.CurrentRow.Index < 0 || _grid.CurrentRow.Index >= _visibleRows.Count)
            {
                reason = _visibleRows.Count == 0 ? "没有匹配的数据行" : "请选中一行数据";
                return false;
            }
            return true;
        }

        private void TryStartPreview()
        {
            if (_closing) return;
            if (_previewHoldAfterPrint)
            {
                _previewPending = false;
                return;
            }
            if (_previewBusy)
            {
                _previewPending = true;
                return;
            }
            if (_printing)
            {
                _previewPending = true;
                return;
            }
            string reason;
            if (!CanPreviewNow(out reason))
            {
                ClearPreviewImage();
                ShowPlaceholder(reason);
                return;
            }
            StartPreview();
        }

        private void UpdatePreviewCopiesLabel()
        {
            UpdatePrintOverview();
            if (_lblPreviewCopies == null) return;
            if (_data == null || _grid == null || _grid.CurrentRow == null)
            {
                _lblPreviewCopies.Text = "预览：未选择行";
                _lblPreviewCopies.ForeColor = GrayText;
                return;
            }
            int gi = _grid.CurrentRow.Index;
            if (gi < 0 || gi >= _visibleRows.Count)
            {
                _lblPreviewCopies.Text = "预览：未选择行";
                _lblPreviewCopies.ForeColor = GrayText;
                return;
            }
            RowData row = _data.Rows[_visibleRows[gi]];
            bool usedDefault;
            bool invalid;
            GetPreviewPrintCountText(row, out usedDefault, out invalid);
            _lblPreviewCopies.Text = BuildPreviewInfo(row);
            if (!row.Checked)
            {
                _lblPreviewCopies.ForeColor = GrayText;
            }
            else if (invalid)
            {
                _lblPreviewCopies.ForeColor = Color.FromArgb(190, 55, 45);
            }
            else if (usedDefault)
            {
                _lblPreviewCopies.ForeColor = Color.FromArgb(160, 98, 20);
            }
            else
            {
                _lblPreviewCopies.ForeColor = GrayText;
            }
            RefreshPreviewStatusText();
        }

        private void RefreshPreviewStatusText()
        {
            if (_statusLabel == null || _data == null || _grid == null || _grid.CurrentRow == null) return;
            string current = _statusLabel.Text ?? "";
            if (!current.StartsWith("预览已更新：", StringComparison.Ordinal)) return;
            int gi = _grid.CurrentRow.Index;
            if (gi < 0 || gi >= _visibleRows.Count) return;
            RowData row = _data.Rows[_visibleRows[gi]];
            _statusLabel.Text = "预览已更新：" + BuildPreviewInfo(row) +
                                (string.IsNullOrEmpty(_templatePath) ? "" : " · " + Path.GetFileName(_templatePath));
        }

        private string BuildPreviewInfo(RowData row)
        {
            if (row == null) return "预览：未选择行";
            string customer = "";
            int custCol = FindColumnIndexForName("客户编码");
            if (custCol >= 0 && row.Values != null && custCol < row.Values.Length)
            {
                customer = (row.Values[custCol] ?? "").Trim();
            }
            if (customer.Length == 0) customer = "—";
            bool usedDefault;
            bool invalid;
            string copies = GetPreviewPrintCountText(row, out usedDefault, out invalid);
            string text = "预览第 " + row.SourceRowIndex + " 行 / 客户编码：" + customer +
                          " / 实际份数：" + copies;
            if (_serialCountCol >= 0)
            {
                text += " / " + Localization.T("serial.column") + "：" + GetSerialCount(row);
            }
            if (!row.Checked) text += "（未勾选，仅预览）";
            return text;
        }

        private void StartPreview()
        {
            _previewBusy = true;
            _previewPending = false;
            int version = _previewRequested;
            _previewRunningVersion = version;

            int gi = _grid.CurrentRow.Index;
            int di = _visibleRows[gi];
            RowData row = _data.Rows[di];
            UpdatePreviewCopiesLabel();
            List<TemplateField> fields = BuildFieldsForRow(row);
            string template = _templatePath;
            string printer = _cmbPrinter.SelectedItem == null ? "" : _cmbPrinter.SelectedItem.ToString();
            string output = Path.Combine(AppPaths.BridgeDir, "preview_" + version.ToString(CultureInfo.InvariantCulture) + "_" + DateTime.Now.Ticks.ToString(CultureInfo.InvariantCulture) + ".png");
            try
            {
                if (File.Exists(output)) File.Delete(output);
            }
            catch { }

            SetStatus("正在生成预览（第 " + row.SourceRowIndex + " 行）…");
            ApplyBusyUi();

            PreviewArg arg = new PreviewArg();
            arg.Template = template;
            arg.Printer = printer;
            arg.Fields = fields;
            arg.Output = output;
            arg.Version = version;

            BackgroundWorker w = new BackgroundWorker();
            w.DoWork += delegate(object s, DoWorkEventArgs e)
            {
                PreviewArg a = (PreviewArg)e.Argument;
                PreviewResult res = new PreviewResult();
                if (a.Version != _previewRequested || _printing || _previewHoldAfterPrint)
                {
                    e.Result = res;
                    return;
                }
                try
                {
                    if (a.Version != _previewRequested || _printing || _previewHoldAfterPrint)
                    {
                        e.Result = res;
                        return;
                    }
                    _bridge.Preview(a.Template, a.Printer, a.Fields, a.Output);
                    if (File.Exists(a.Output))
                    {
                        using (FileStream fs = new FileStream(a.Output, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                        using (Image img = Image.FromStream(fs))
                        {
                            res.Image = new Bitmap(img);
                        }
                        try { File.Delete(a.Output); } catch { }
                    }
                    else
                    {
                        res.Error = "BarTender 没有生成预览图片。";
                    }
                }
                catch (Exception ex)
                {
                    res.Error = ex.Message;
                    AppPaths.Log("Preview error: " + ex);
                }
                e.Result = res;
            };
            w.RunWorkerCompleted += delegate(object s, RunWorkerCompletedEventArgs e)
            {
                _previewBusy = false;
                if (_closing || this.IsDisposed)
                {
                    PreviewResult rr = e.Result as PreviewResult;
                    if (rr != null && rr.Image != null) rr.Image.Dispose();
                    return;
                }
                PreviewResult res = e.Result as PreviewResult;
                if (res == null)
                {
                    AppPaths.Log("Preview worker returned no result.");
                }
                else if (res.Error != null)
                {
                    if (res.Image != null) res.Image.Dispose();
                    if (version == _previewRequested)
                    {
                        ClearPreviewImage();
                        ShowPlaceholder(FormatPreviewError(res.Error, template));
                        SetStatus("预览失败：请查看预览区提示");
                    }
                }
                else if (res.Image != null)
                {
                    if (version == _previewRequested)
                    {
                        ShowPreviewImage(res.Image);
                        SetStatus("预览已更新：" + BuildPreviewInfo(row) + " · " + Path.GetFileName(template));
                    }
                    else
                    {
                        res.Image.Dispose();
                    }
                }

                if (version != _previewRequested) _previewPending = true;
                ApplyBusyUi();
                if (_previewPending)
                {
                    _previewPending = false;
                    TryStartPreview();
                }
            };
            w.RunWorkerAsync(arg);
            ApplyBusyUi();
        }

        private static bool ContainsAny(string text, params string[] terms)
        {
            if (string.IsNullOrEmpty(text)) return false;
            for (int i = 0; i < terms.Length; i++)
            {
                if (text.IndexOf(terms[i], StringComparison.OrdinalIgnoreCase) >= 0) return true;
            }
            return false;
        }

        private static string FormatPreviewError(string raw, string template)
        {
            string detail = (raw ?? "").Trim();
            if (string.IsNullOrEmpty(template) || !File.Exists(template))
            {
                return "模板文件不存在或已被移动：\r\n" + (template ?? "(未选择)") +
                       "\r\n请重新选择模板后再点「刷新预览」。";
            }
            if (ContainsAny(detail, "Field [", "Read fields", "NamedSubString", "字段"))
            {
                return "模板字段缺失或命名不一致：\r\n" + detail +
                       "\r\n请打开模板核对命名字段，或点击「字段映射…」重新匹配。";
            }
            if (ContainsAny(detail, "Preview export", "导出") &&
                ContainsAny(detail, "Access", "denied", "拒绝", "权限", "0x80070005"))
            {
                return "导出预览图片失败：目标目录无写入权限。\r\n" + detail +
                       "\r\n请检查程序目录与临时目录的写入权限，避免把程序放在只读目录。";
            }
            if (ContainsAny(detail, "BarTender 启动", "桥接启动", "无法启动 BarTender", "CreateObject",
                            "ActiveX", "80080005", "429", "未安装", "cannot create",
                            "桥接脚本已退出", "BarTender 操作超时", "未返回结果文件"))
            {
                return "BarTender 未启动或未安装：\r\n" + detail +
                       "\r\n请确认已安装 BarTender Automation 版，并关闭可能残留的隐藏 BarTender 进程后重试。";
            }
            if (ContainsAny(detail, "being used", "正在使用", "sharing violation", "0x80070020",
                            "0x80070021", "used by another process", "Open template"))
            {
                return "模板无法打开，可能尚未保存或正在 BarTender 编辑器中占用：\r\n" + detail +
                       "\r\n请在 BarTender 中保存并关闭模板后，再点击「刷新预览」。";
            }
            if (ContainsAny(detail, "printer", "打印机", "打印驱动", "驱动"))
            {
                return "打印机驱动异常或所选打印机不可用：\r\n" + detail +
                       "\r\n请检查打印机驱动、所选打印机队列和连接状态。";
            }
            if (ContainsAny(detail, "preview file", "没有生成预览", "Preview file"))
            {
                return "BarTender 没有生成预览图片：\r\n" + detail +
                       "\r\n请检查模板是否有效、输出目录是否可写、预览用打印机驱动是否正常。";
            }
            return "预览失败：\r\n" + detail + "\r\n请检查模板文件、BarTender 运行状态、字段命名和打印机驱动。";
        }

        private List<TemplateField> BuildFieldsForRow(RowData row)
        {
            List<TemplateField> fields = new List<TemplateField>();
            if (string.IsNullOrEmpty(_templatePath) || _templateFields.Count == 0) return fields;
            Dictionary<string, string> map = _settings.GetMapping(_templatePath);
            for (int i = 0; i < _templateFields.Count; i++)
            {
                string field = _templateFields[i];
                string colName;
                if (!map.TryGetValue(field, out colName) || string.IsNullOrEmpty(colName)) continue;
                int ci;
                if (!_columnIndex.TryGetValue(colName, out ci)) continue;
                string val = (ci >= 0 && row.Values != null && ci < row.Values.Length) ? (row.Values[ci] ?? "") : "";
                TemplateField tf = new TemplateField();
                tf.Name = field;
                tf.Value = val;
                fields.Add(tf);
            }
            return fields;
        }

        private void ShowPreviewImage(Bitmap bmp)
        {
            Bitmap old = _previewImage;
            _previewImage = bmp;
            _lblPlaceholder.Visible = false;
            _picPreview.Visible = true;
            _picPreview.Image = bmp;
            if (old != null) old.Dispose();
            try { _previewPanel.AutoScrollPosition = new Point(0, 0); } catch { }
            ApplyZoom();
            RefreshControlStates();
        }

        private void ClearPreviewImage()
        {
            _picPreview.Visible = false;
            _picPreview.Image = null;
            if (_previewImage != null)
            {
                _previewImage.Dispose();
                _previewImage = null;
            }
            _lblPlaceholder.Visible = true;
            _lblPlaceholder.BringToFront();
            try { _previewPanel.AutoScrollMinSize = new Size(0, 0); } catch { }
            RefreshControlStates();
        }

        private void ShowPlaceholder(string text)
        {
            ClearPreviewImage();
            _lblPlaceholder.Text = text;
        }

        private void OnPreviewPanelResize(object sender, EventArgs e)
        {
            if (_zoomMode == "Fit" || _zoomMode == "Aspect") ApplyZoom();
        }

        private void OnPreviewMouseWheel(object sender, MouseEventArgs e)
        {
            if (_previewImage == null) return;
            StepZoom(e.Delta > 0 ? 1 : -1);
        }

        private void ApplyZoom()
        {
            if (_previewImage == null || _previewPanel == null) return;
            if (_zoomMode == "Aspect")
            {
                int availW = Math.Max(20, _previewPanel.ClientSize.Width);
                int availH = Math.Max(20, _previewPanel.ClientSize.Height);
                double sx = (double)availW / Math.Max(1, _previewImage.Width);
                double sy = (double)availH / Math.Max(1, _previewImage.Height);
                double s = Math.Max(sx, sy);
                int w = Math.Max(1, (int)Math.Round(_previewImage.Width * s));
                int h = Math.Max(1, (int)Math.Round(_previewImage.Height * s));
                if (w < availW && w >= availW - 2) w = availW;
                if (h < availH && h >= availH - 2) h = availH;
                _picPreview.Size = new Size(w, h);
            }
            else if (_zoomMode == "Fit")
            {
                int availW = _previewPanel.ClientSize.Width - 28;
                int availH = _previewPanel.ClientSize.Height - 28;
                if (availW < 20) availW = 20;
                if (availH < 20) availH = 20;
                double s = Math.Min((double)availW / _previewImage.Width, (double)availH / _previewImage.Height);
                if (s <= 0) s = 1;
                int w = Math.Max(1, (int)Math.Round(_previewImage.Width * s));
                int h = Math.Max(1, (int)Math.Round(_previewImage.Height * s));
                _picPreview.Size = new Size(w, h);
            }
            else
            {
                double s = double.Parse(_zoomMode, CultureInfo.InvariantCulture);
                int w = Math.Max(1, (int)Math.Round(_previewImage.Width * s));
                int h = Math.Max(1, (int)Math.Round(_previewImage.Height * s));
                _picPreview.Size = new Size(w, h);
            }
            CenterPreview();
        }

        private void CenterPreview()
        {
            if (_picPreview == null || _previewPanel == null) return;
            int pw = _previewPanel.ClientSize.Width;
            int ph = _previewPanel.ClientSize.Height;
            bool larger = _picPreview.Width > pw || _picPreview.Height > ph;
            if (larger)
            {
                _previewPanel.AutoScrollMinSize = _picPreview.Size;
                _picPreview.Location = new Point(0, 0);
            }
            else
            {
                _previewPanel.AutoScrollMinSize = new Size(0, 0);
                int x = (pw - _picPreview.Width) / 2;
                int y = (ph - _picPreview.Height) / 2;
                if (x < 0) x = 0;
                if (y < 0) y = 0;
                _picPreview.Location = new Point(x, y);
            }
        }

        // ============================================================
        // printing
        // ============================================================

        private void OnStopPrintClick(object sender, EventArgs e)
        {
            if (!_printing) return;
            if (_printCancelRequested) return;
            _printCancelRequested = true;
            if (_btnStopPrint != null) _btnStopPrint.Enabled = false;
            SetStatus("正在停止：当前行完成后停止…");
        }

        private void OnPrintClick(object sender, EventArgs e)
        {
            if (_printing) return;
            if (_loadingExcel || _openingTemplate)
            {
                BlockPrint("数据或模板正在加载，请稍候再打印。");
                return;
            }
            if (_printerDefaultsLoading)
            {
                BlockPrint("正在读取打印机默认参数，请稍候再打印。");
                return;
            }
            if (!EnsureActivated())
            {
                LogBlockedPrint("软件尚未激活。");
                return;
            }
            if (_data == null || _data.Rows.Count == 0)
            {
                BlockPrint("没有可用的数据，请先打开 Excel。");
                return;
            }
            if (string.IsNullOrEmpty(_settings.ExcelPath) || !File.Exists(_settings.ExcelPath))
            {
                BlockPrint("Excel 文件不存在：\r\n" + (_settings.ExcelPath ?? "") +
                           "\r\n请重新选择 Excel 并读取数据后再打印。");
                return;
            }
            string excelReadError = GetExcelReadCheckMessage(_settings.ExcelPath);
            if (!string.IsNullOrEmpty(excelReadError))
            {
                BlockPrint(excelReadError + "\r\n请重新读取 Excel 后再打印。");
                return;
            }
            if (string.IsNullOrEmpty(_templatePath) || !File.Exists(_templatePath))
            {
                BlockPrint("模板文件不存在：\r\n" + (_templatePath ?? "") +
                           "\r\n请重新选择模板并刷新预览后再打印。");
                return;
            }
            if (string.IsNullOrEmpty(_loadedTemplate) || _loadedTemplate != _templatePath)
            {
                BlockPrint("模板尚未成功打开。\r\n请等待模板加载完成，或点击「刷新预览」后再打印。");
                return;
            }

            List<string> missingFields = new List<string>();
            List<KeyValuePair<string, int>> fieldMap = BuildPrintFieldMap(missingFields);
            if (missingFields.Count > 0)
            {
                string missingText = string.Join("、", missingFields.ToArray());
                DialogResult proceed = Localization.ShowMessageBox(this,
                    "模板字段尚未全部映射：\r\n" + missingText +
                    "\r\n\r\n未映射字段不会被数据替换，可能显示模板默认内容或空白。\r\n仍要继续打印吗？",
                    "字段未全部映射", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
                if (proceed != DialogResult.Yes)
                {
                    SetStatus("已取消打印：模板字段未全部映射");
                    return;
                }
            }

            string printer = GetSelectedPrinterName();
            if (string.IsNullOrEmpty(printer))
            {
                BlockPrint("请先选择打印机。");
                return;
            }
            _printerStatusVersion++;
            PrinterStatusInfo printerStatus = PrinterStatusService.Query(printer);
            SetPrinterStatusLabel(printerStatus);
            if (printerStatus.IsBlocking)
            {
                BlockPrint("打印前检查未通过：\r\n" + printerStatus.BlockingMessage);
                return;
            }
            if (_selectedCount <= 0)
            {
                BlockPrint("已选 0 行，请先勾选要打印的行。");
                return;
            }
            int fallbackRows;
            long totalCopies;
            List<PrintItem> items = BuildPrintItems(out fallbackRows, out totalCopies);
            if (items.Count == 0)
            {
                BlockPrint("已勾选的行中没有可打印的数据。");
                return;
            }

            string signature = BuildPrintSignature(_templatePath, printer, items);
            string missingDataWarning = BuildMissingDataSourceWarning(items);
            if (missingDataWarning.Length > 0 && _popupPolicy == PrintPopupPolicy.All)
            {
                if (Localization.ShowMessageBox(this, missingDataWarning, "数据未填写", MessageBoxButtons.YesNo,
                    MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            }

            int? selectedSpeed = _currentPrinterIsZebra ? GetSelectedSpeed() : null;
            int? selectedDensity = _currentPrinterIsZebra ? GetSelectedDensity() : null;
            int? speedToApply = _currentPrinterIsZebra ? selectedSpeed : null;
            int? densityToApply = _currentPrinterIsZebra ? selectedDensity : null;
            string msg = "即将打印：\r\n" +
                         "  数据行：" + items.Count.ToString(CultureInfo.InvariantCulture) + " 行\r\n" +
                         "  标签总数：" + totalCopies.ToString("N0", CultureInfo.InvariantCulture) + " 张\r\n";
            if (fallbackRows > 0)
            {
                msg += "  按默认份数：" + fallbackRows.ToString(CultureInfo.InvariantCulture) + " 行（" +
                       (_defaultCopiesEnabled ? GetDefaultCopiesValue() : 1).ToString(CultureInfo.InvariantCulture) + " 份）\r\n";
            }
            bool hasSerialization = false;
            for (int xi = 0; xi < items.Count; xi++)
            {
                if (items[xi].SerialCount > 1) { hasSerialization = true; break; }
            }
            if (hasSerialization) msg += "  " + Localization.T("serial.job_line") + "\r\n";
            msg += "  打印机：" + printer + "\r\n" +
                   "  打印机状态：" + printerStatus.Display + "\r\n" +
                   "  模板：" + Path.GetFileName(_templatePath) + "\r\n";
            if (_printCountCol < 0)
            {
                msg += _defaultCopiesEnabled
                    ? "  （未找到 Excel「打印份数」列，已勾选行使用默认份数）\r\n"
                    : "  （未找到 Excel「打印份数」列，已勾选行按 1 张打印）\r\n";
            }
            if (_currentPrinterIsZebra)
            {
                msg += "  打印速度：" + (selectedSpeed.HasValue ? selectedSpeed.Value + " ips" : "打印机当前设置") + "\r\n" +
                       "  打印浓度：" + (selectedDensity.HasValue ? selectedDensity.Value.ToString(CultureInfo.InvariantCulture) : "打印机当前设置") + "\r\n";
                if (speedToApply.HasValue || densityToApply.HasValue)
                {
                    msg += "  （打印前会把这些值写入 Zebra 打印机）\r\n";
                }
            }
            if (totalCopies > 500)
            {
                msg += "\r\n本次标签数量较大，请确认无误。\r\n";
            }
            msg += "\r\n确定开始打印吗？";
            if (_popupPolicy == PrintPopupPolicy.Confirm)
            {
                string details = "";
                if (missingDataWarning.Length > 0)
                {
                    string warningDetail = missingDataWarning;
                    string questionTail = "\r\n\r\n是否仍要打印？";
                    if (warningDetail.EndsWith(questionTail, StringComparison.Ordinal))
                    {
                        warningDetail = warningDetail.Substring(0, warningDetail.Length - questionTail.Length);
                    }
                    details += warningDetail + "\r\n\r\n";
                }
                if (details.Length > 0) msg = details + msg;
            }
            if (_popupPolicy != PrintPopupPolicy.None)
            {
                if (Localization.ShowMessageBox(this, msg, "确认打印", MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                        MessageBoxDefaultButton.Button2) != DialogResult.Yes)
                {
                    SetStatus("已取消打印");
                    return;
                }
            }

            PrintContext ctx = new PrintContext();
            ctx.Template = _templatePath;
            ctx.Printer = printer;
            ctx.Items = items;
            ctx.FieldMap = fieldMap;
            ctx.TotalCopies = totalCopies;
            ctx.SpeedToApply = speedToApply;
            ctx.DensityToApply = densityToApply;
            ctx.Signature = signature;
            ctx.ExcelPath = _settings.ExcelPath;
            ctx.SheetName = _data.SheetName;

            _printCancelRequested = false;
            _printing = true;
            if (_previewTimer != null) _previewTimer.Stop();
            _previewRequested++;
            _previewPending = false;
            _previewHoldAfterPrint = true;
            ApplyBusyUi();
            _progress.Style = ProgressBarStyle.Continuous;
            _progress.Maximum = 100;
            _progress.Value = 0;
            SetStatus("正在准备打印…");

            BackgroundWorker w = new BackgroundWorker();
            w.WorkerReportsProgress = true;
            w.WorkerSupportsCancellation = true;
            w.DoWork += delegate(object s, DoWorkEventArgs ev)
            {
                PrintContext c = (PrintContext)ev.Argument;
                PrintResult result = new PrintResult();
                result.TotalRows = c.Items.Count;
                result.TotalCopies = c.TotalCopies;
                bool inRowLoop = false;
                try
                {
                    if (c.SpeedToApply.HasValue || c.DensityToApply.HasValue)
                    {
                        try
                        {
                            ZebraPrinter.ApplyDefaults(c.Printer, c.SpeedToApply, c.DensityToApply);
                            result.ZebraApplied = true;
                            result.AppliedSpeed = c.SpeedToApply;
                            result.AppliedDensity = c.DensityToApply;
                        }
                        catch (Exception ex)
                        {
                            result.Success = false;
                            result.Error = "无法把速度/浓度写入 Zebra 打印机：" + ex.Message;
                        }
                    }
                    if (result.Success)
                    {
                        for (int i = 0; i < c.Items.Count; i++)
                        {
                            if (_printCancelRequested)
                            {
                                result.Cancelled = true;
                                break;
                            }
                            PrintItem it = c.Items[i];
                            inRowLoop = true;
                            int pctBefore = (int)(((long)i * 100L) / c.Items.Count);
                            ((BackgroundWorker)s).ReportProgress(pctBefore,
                                "正在打印：第 " + (i + 1).ToString(CultureInfo.InvariantCulture) + " / " +
                                c.Items.Count.ToString(CultureInfo.InvariantCulture) + " 行，本行 " +
                                ((long)it.Copies * Math.Max(1, it.SerialCount)).ToString(CultureInfo.InvariantCulture) + " 张" +
                                (it.UsedDefault ? "（默认份数）" : ""));

                            List<TemplateField> vals = new List<TemplateField>();
                            for (int k = 0; k < c.FieldMap.Count; k++)
                            {
                                KeyValuePair<string, int> pair = c.FieldMap[k];
                                string v = (pair.Value >= 0 && it.Row.Values != null && pair.Value < it.Row.Values.Length)
                                    ? (it.Row.Values[pair.Value] ?? "") : "";
                                TemplateField tf = new TemplateField();
                                tf.Name = pair.Key;
                                tf.Value = v;
                                vals.Add(tf);
                            }
                            PrintAttempt attempt = _bridge.Print(c.Template, c.Printer, vals, it.Copies, it.SerialCount);
                            if (attempt == null)
                            {
                                throw new BridgeException("BarTender 打印调用没有返回任务状态。");
                            }
                            if (attempt.WatcherAvailable)
                            {
                                if (!attempt.JobObserved)
                                {
                                    throw new BridgeException("Windows 打印队列中没有检测到新的打印任务（BarTender PrintOut 返回 " +
                                                              attempt.PrintOutCode + "）。请检查打印机驱动、连接和队列状态。");
                                }
                            }
                            else
                            {
                                if (!result.QueueVerificationUnavailable)
                                {
                                    AppPaths.Log("Print job watcher unavailable for printer: " + c.Printer);
                                }
                                result.QueueVerificationUnavailable = true;
                            }
                            result.CompletedRows++;
                            result.CompletedCopies += (long)it.Copies * Math.Max(1, it.SerialCount);
                            int pct = (int)(((long)(i + 1) * 100L) / c.Items.Count);
                            if (pct > 100) pct = 100;
                            ((BackgroundWorker)s).ReportProgress(pct,
                                "正在打印：第 " + (i + 1).ToString(CultureInfo.InvariantCulture) + " / " +
                                c.Items.Count.ToString(CultureInfo.InvariantCulture) + " 行已完成（本行 " +
                                ((long)it.Copies * Math.Max(1, it.SerialCount)).ToString(CultureInfo.InvariantCulture) + " 张）");
                            System.Threading.Thread.Sleep(40);
                        }
                    }
                }
                catch (Exception ex)
                {
                    result.Success = false;
                    result.Error = ex.Message;
                    if (inRowLoop && result.CompletedRows < c.Items.Count)
                    {
                        result.FailedSourceRow = c.Items[result.CompletedRows].Row.SourceRowIndex;
                    }
                    AppPaths.Log("Print error: " + ex);
                }
                // Keep the BarTender automation instance alive after a
                // successful print.  Shutting it down here and immediately
                // starting a fresh instance on the next click made a repeated
                // PrintOut return success without creating a spool job.
                // The bridge is still shut down when the user opens the
                // template designer or leaves the workspace, so it does not
                // keep the template file locked for editing.
                ev.Result = result;
            };
            w.ProgressChanged += delegate(object s, ProgressChangedEventArgs ev)
            {
                if (_closing || this.IsDisposed) return;
                _progress.Value = Math.Max(0, Math.Min(100, ev.ProgressPercentage));
                string info = ev.UserState as string;
                if (!string.IsNullOrEmpty(info)) SetStatus(info);
                else SetStatus("正在打印… " + ev.ProgressPercentage + "%");
            };
            w.RunWorkerCompleted += delegate(object s, RunWorkerCompletedEventArgs ev)
            {
                _printing = false;
                _progress.Visible = false;
                PrintResult res = ev.Result as PrintResult;
                if (res != null && res.ZebraApplied && string.Equals(ctx.Printer, _settings.PrinterName, StringComparison.OrdinalIgnoreCase))
                {
                    PrinterDefaults pd = _settings.GetPrinterDefaults(ctx.Printer);
                    if (res.AppliedSpeed.HasValue)
                    {
                        _printerDefaultSpeed = res.AppliedSpeed;
                        pd.Speed = res.AppliedSpeed;
                    }
                    if (res.AppliedDensity.HasValue)
                    {
                        _printerDefaultDensity = res.AppliedDensity;
                        pd.Density = res.AppliedDensity;
                    }
                    SaveSettings();
                }

                string outcome;
                string errorText = "";
                if (ev.Error != null)
                {
                    outcome = "失败";
                    errorText = ev.Error.Message;
                }
                else if (res == null)
                {
                    outcome = "失败";
                    errorText = "打印任务没有返回结果。";
                }
                else if (!res.Success)
                {
                    outcome = "失败";
                    errorText = res.Error ?? "";
                }
                else if (res.Cancelled)
                {
                    outcome = "已停止";
                    errorText = "用户停止打印。";
                }
                else
                {
                    outcome = "成功";
                }
                WritePrintLog(ctx, res, outcome, errorText);
                try
                {
                    if (!string.IsNullOrEmpty(_managedSchemeId) && (outcome == "成功" || (res != null && res.CompletedRows > 0)))
                        ManagerStore.RecordSchemeUse(_managedSchemeId);
                }
                catch (Exception ex) { AppPaths.Log("记录方案使用次数失败: " + ex.Message); }
                _printCancelRequested = false;
                _previewPending = false;
                if (_closing || this.IsDisposed) return;
                ApplyBusyUi();
                bool showPopups = _popupPolicy == PrintPopupPolicy.All;
                if (outcome == "成功" && _multiSelectMode)
                {
                    ClearAllCheckedRows();
                }

                if (ev.Error != null)
                {
                    SetStatus("打印出错：" + (ev.Error.Message ?? "").Replace("\r", " ").Replace("\n", " "));
                    if (showPopups)
                    {
                        Localization.ShowMessageBox(this, "打印出错：\r\n" + ev.Error.Message, "打印", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                else if (res == null)
                {
                    SetStatus("打印失败：打印任务没有返回结果。");
                    if (showPopups)
                    {
                        Localization.ShowMessageBox(this, "打印任务没有返回结果。", "打印", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                }
                else if (!res.Success)
                {
                    if (PromptContinueAfterInterruption(ctx, res, 0, 0)) return;
                    string m = "打印中断。\r\n";
                    if (res.FailedSourceRow > 0) m += "失败位置：Excel 第 " + res.FailedSourceRow + " 行。\r\n";
                    m += "之前已成功：" + res.CompletedRows + " 行，" + res.CompletedCopies.ToString("N0", CultureInfo.InvariantCulture) + " 张。\r\n";
                    m += "原因：" + res.Error + "\r\n\r\n请检查打印机后，重新勾选尚未打印的行再试。";
                    SetStatus("打印中断：已成功 " + res.CompletedRows + " 行，" + res.CompletedCopies.ToString("N0", CultureInfo.InvariantCulture) + " 张");
                    if (showPopups)
                    {
                        Localization.ShowMessageBox(this, m, "打印中断", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
                else if (res.Cancelled)
                {
                    SetStatus("打印已停止：已完成 " + res.CompletedRows + " / " + res.TotalRows + " 行");
                    if (showPopups)
                    {
                        Localization.ShowMessageBox(this,
                            "打印已停止。\r\n已完成 " + res.CompletedRows + " / " + res.TotalRows + " 行，" +
                            res.CompletedCopies.ToString("N0", CultureInfo.InvariantCulture) + " 张标签。\r\n" +
                            "尚未打印的行仍保持勾选，可根据需要再次打印。",
                            "打印已停止", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                else
                {
                    SetStatus("打印完成：" + res.CompletedRows + " 行 / " + res.CompletedCopies.ToString("N0", CultureInfo.InvariantCulture) + " 张");
                    string verification = res.QueueVerificationUnavailable
                        ? "\r\n注意：部分打印任务未能由 Windows 打印队列监控确认，请检查打印机是否实际出纸。"
                        : "\r\nWindows 打印队列已检测到打印任务。";
                    if (showPopups)
                    {
                        Localization.ShowMessageBox(this,
                            "打印完成。\r\n共 " + res.CompletedRows + " 行，" + res.CompletedCopies.ToString("N0", CultureInfo.InvariantCulture) +
                            " 张标签。" + verification,
                            "打印", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
                // 预览在打印后保持暂停；下次用户操作会重新启动桥接并生成最新预览。
            };
            w.RunWorkerAsync(ctx);
            ApplyBusyUi();
        }

        private bool PromptContinueAfterInterruption(PrintContext ctx, PrintResult res, int priorRows, long priorCopies)
        {
            if (ctx == null || res == null || ctx.Items == null || ctx.IsTest) return false;
            if (res.Success || res.Cancelled) return false;
            if (res.TotalRows <= 0 || res.CompletedRows <= 0 || res.CompletedRows >= res.TotalRows) return false;

            int doneRows = priorRows + res.CompletedRows;
            long doneCopies = priorCopies + res.CompletedCopies;
            int totalRows = priorRows + res.TotalRows;
            long totalCopies = priorCopies + res.TotalCopies;
            int remaining = res.TotalRows - res.CompletedRows;
            long remainingCopies = 0;
            for (int i = res.CompletedRows; i < ctx.Items.Count && i < res.TotalRows; i++)
            {
                remainingCopies += (long)ctx.Items[i].Copies * Math.Max(1, ctx.Items[i].SerialCount);
            }

            StringBuilder sb = new StringBuilder();
            sb.Append("打印已中断。\r\n");
            sb.Append("已完成：").Append(doneRows.ToString(CultureInfo.InvariantCulture)).Append(" 行 / ")
              .Append(doneCopies.ToString("N0", CultureInfo.InvariantCulture)).Append(" 张。\r\n");
            sb.Append("本批共：").Append(totalRows.ToString(CultureInfo.InvariantCulture)).Append(" 行 / ")
              .Append(totalCopies.ToString("N0", CultureInfo.InvariantCulture)).Append(" 张。\r\n");
            if (res.FailedSourceRow > 0)
            {
                sb.Append("失败位置：Excel 第 ").Append(res.FailedSourceRow.ToString(CultureInfo.InvariantCulture)).Append(" 行。\r\n");
            }
            sb.Append("原因：").Append(res.Error ?? "").Append("\r\n\r\n");
            sb.Append("剩余 ").Append(remaining.ToString(CultureInfo.InvariantCulture)).Append(" 行（")
              .Append(remainingCopies.ToString("N0", CultureInfo.InvariantCulture)).Append(" 张）。\r\n");
            sb.Append("是否继续打印剩余内容？");

            SetStatus("打印中断：已成功 " + doneRows.ToString(CultureInfo.InvariantCulture) + " 行，" +
                      doneCopies.ToString("N0", CultureInfo.InvariantCulture) + " 张");
            DialogResult proceed = Localization.ShowMessageBox(this, sb.ToString(), "打印中断 - 是否继续打印",
                MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button1);
            if (proceed == DialogResult.Yes)
            {
                PrintContext next = new PrintContext();
                next.Template = ctx.Template;
                next.Printer = ctx.Printer;
                next.Items = ctx.Items.GetRange(res.CompletedRows, remaining);
                next.FieldMap = ctx.FieldMap;
                next.TotalCopies = remainingCopies;
                next.Signature = BuildPrintSignature(next.Template, next.Printer, next.Items);
                next.ExcelPath = ctx.ExcelPath;
                next.SheetName = ctx.SheetName;
                next.IsTest = false;
                StartContinuationPrint(next, doneRows, doneCopies);
                return true;
            }
            SetStatus("打印已停止：已成功 " + doneRows.ToString(CultureInfo.InvariantCulture) + " 行，" +
                      doneCopies.ToString("N0", CultureInfo.InvariantCulture) + " 张；剩余 " +
                      remaining.ToString(CultureInfo.InvariantCulture) + " 行未打印");
            return true;
        }

        private void StartContinuationPrint(PrintContext ctx, int priorRows, long priorCopies)
        {
            if (ctx == null || ctx.Items == null || ctx.Items.Count == 0) return;
            if (_closing || this.IsDisposed) return;
            int totalRowsAll = priorRows + ctx.Items.Count;
            long totalCopiesAll = priorCopies + ctx.TotalCopies;
            _printCancelRequested = false;
            _printing = true;
            if (_previewTimer != null) _previewTimer.Stop();
            _previewRequested++;
            _previewPending = false;
            _previewHoldAfterPrint = true;
            ApplyBusyUi();
            _progress.Style = ProgressBarStyle.Continuous;
            _progress.Maximum = 100;
            _progress.Value = 0;
            SetStatus("正在继续打印剩余 " + ctx.Items.Count.ToString(CultureInfo.InvariantCulture) + " 行…");

            BackgroundWorker w = new BackgroundWorker();
            w.WorkerReportsProgress = true;
            w.WorkerSupportsCancellation = true;
            w.DoWork += delegate(object s, DoWorkEventArgs ev)
            {
                PrintContext c = (PrintContext)ev.Argument;
                PrintResult result = new PrintResult();
                result.TotalRows = c.Items.Count;
                result.TotalCopies = c.TotalCopies;
                bool inRowLoop = false;
                try
                {
                    for (int i = 0; i < c.Items.Count; i++)
                    {
                        if (_printCancelRequested)
                        {
                            result.Cancelled = true;
                            break;
                        }
                        PrintItem it = c.Items[i];
                        inRowLoop = true;
                        int overallRow = priorRows + i + 1;
                        int pctBefore = (int)(((long)(priorRows + i) * 100L) / totalRowsAll);
                        ((BackgroundWorker)s).ReportProgress(pctBefore,
                            "继续打印：第 " + overallRow.ToString(CultureInfo.InvariantCulture) + " / " +
                            totalRowsAll.ToString(CultureInfo.InvariantCulture) + " 行，本行 " +
                            ((long)it.Copies * Math.Max(1, it.SerialCount)).ToString(CultureInfo.InvariantCulture) + " 张" +
                            (it.UsedDefault ? "（默认份数）" : ""));

                        List<TemplateField> vals = new List<TemplateField>();
                        for (int k = 0; k < c.FieldMap.Count; k++)
                        {
                            KeyValuePair<string, int> pair = c.FieldMap[k];
                            string v = (pair.Value >= 0 && it.Row.Values != null && pair.Value < it.Row.Values.Length)
                                ? (it.Row.Values[pair.Value] ?? "") : "";
                            TemplateField tf = new TemplateField();
                            tf.Name = pair.Key;
                            tf.Value = v;
                            vals.Add(tf);
                        }
                        PrintAttempt attempt = _bridge.Print(c.Template, c.Printer, vals, it.Copies, it.SerialCount);
                        if (attempt == null)
                        {
                            throw new BridgeException("BarTender 打印调用没有返回任务状态。");
                        }
                        if (attempt.WatcherAvailable)
                        {
                            if (!attempt.JobObserved)
                            {
                                throw new BridgeException("Windows 打印队列中没有检测到新的打印任务（BarTender PrintOut 返回 " +
                                                          attempt.PrintOutCode + "）。请检查打印机驱动、连接和队列状态。");
                            }
                        }
                        else
                        {
                            if (!result.QueueVerificationUnavailable)
                            {
                                AppPaths.Log("Print job watcher unavailable for printer: " + c.Printer);
                            }
                            result.QueueVerificationUnavailable = true;
                        }
                        result.CompletedRows++;
                        result.CompletedCopies += (long)it.Copies * Math.Max(1, it.SerialCount);
                        int pct = (int)(((long)(priorRows + i + 1) * 100L) / totalRowsAll);
                        if (pct > 100) pct = 100;
                        ((BackgroundWorker)s).ReportProgress(pct,
                            "继续打印：第 " + overallRow.ToString(CultureInfo.InvariantCulture) + " / " +
                            totalRowsAll.ToString(CultureInfo.InvariantCulture) + " 行已完成（本行 " +
                            ((long)it.Copies * Math.Max(1, it.SerialCount)).ToString(CultureInfo.InvariantCulture) + " 张）");
                        System.Threading.Thread.Sleep(40);
                    }
                }
                catch (Exception ex)
                {
                    result.Success = false;
                    result.Error = ex.Message;
                    if (inRowLoop && result.CompletedRows < c.Items.Count)
                    {
                        result.FailedSourceRow = c.Items[result.CompletedRows].Row.SourceRowIndex;
                    }
                    AppPaths.Log("Continue print error: " + ex);
                }
                ev.Result = result;
            };
            w.ProgressChanged += delegate(object s, ProgressChangedEventArgs ev)
            {
                if (_closing || this.IsDisposed) return;
                _progress.Value = Math.Max(0, Math.Min(100, ev.ProgressPercentage));
                string info = ev.UserState as string;
                if (!string.IsNullOrEmpty(info)) SetStatus(info);
                else SetStatus("正在继续打印… " + ev.ProgressPercentage + "%");
            };
            w.RunWorkerCompleted += delegate(object s, RunWorkerCompletedEventArgs ev)
            {
                _printing = false;
                _progress.Visible = false;
                PrintResult res = ev.Result as PrintResult;
                string outcome;
                string errorText = "";
                if (ev.Error != null)
                {
                    outcome = "失败";
                    errorText = ev.Error.Message;
                }
                else if (res == null)
                {
                    outcome = "失败";
                    errorText = "打印任务没有返回结果。";
                }
                else if (!res.Success)
                {
                    outcome = "失败";
                    errorText = res.Error ?? "";
                }
                else if (res.Cancelled)
                {
                    outcome = "已停止";
                    errorText = "用户停止打印。";
                }
                else
                {
                    outcome = "成功";
                }
                WritePrintLog(ctx, res, outcome, errorText);
                _printCancelRequested = false;
                _previewPending = false;
                if (_closing || this.IsDisposed) return;
                ApplyBusyUi();
                bool showPopups = _popupPolicy == PrintPopupPolicy.All;
                int doneRowsAll = priorRows + (res == null ? 0 : res.CompletedRows);
                long doneCopiesAll = priorCopies + (res == null ? 0 : res.CompletedCopies);
                if (outcome == "成功")
                {
                    if (_multiSelectMode) ClearAllCheckedRows();
                    SetStatus("打印完成：" + totalRowsAll.ToString(CultureInfo.InvariantCulture) + " 行 / " +
                              totalCopiesAll.ToString("N0", CultureInfo.InvariantCulture) + " 张");
                    string verification = (res != null && res.QueueVerificationUnavailable)
                        ? "\r\n注意：部分打印任务未能由 Windows 打印队列监控确认，请检查打印机是否实际出纸。"
                        : "\r\nWindows 打印队列已检测到打印任务。";
                    if (showPopups)
                    {
                        Localization.ShowMessageBox(this,
                            "打印完成。\r\n共 " + totalRowsAll.ToString(CultureInfo.InvariantCulture) + " 行，" +
                            totalCopiesAll.ToString("N0", CultureInfo.InvariantCulture) + " 张标签。" + verification,
                            "打印", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    return;
                }
                if (outcome == "已停止")
                {
                    SetStatus("打印已停止：已完成 " + doneRowsAll.ToString(CultureInfo.InvariantCulture) + " / " +
                              totalRowsAll.ToString(CultureInfo.InvariantCulture) + " 行");
                    if (showPopups)
                    {
                        Localization.ShowMessageBox(this,
                            "打印已停止。\r\n已完成 " + doneRowsAll.ToString(CultureInfo.InvariantCulture) + " / " +
                            totalRowsAll.ToString(CultureInfo.InvariantCulture) + " 行，" +
                            doneCopiesAll.ToString("N0", CultureInfo.InvariantCulture) + " 张标签。\r\n" +
                            "尚未打印的行仍保持勾选，可根据需要再次打印。",
                            "打印已停止", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    return;
                }
                if (PromptContinueAfterInterruption(ctx, res, priorRows, priorCopies)) return;
                string m = "打印中断。\r\n";
                if (res != null && res.FailedSourceRow > 0) m += "失败位置：Excel 第 " + res.FailedSourceRow + " 行。\r\n";
                m += "之前已完成：" + doneRowsAll.ToString(CultureInfo.InvariantCulture) + " 行，" +
                     doneCopiesAll.ToString("N0", CultureInfo.InvariantCulture) + " 张。\r\n";
                m += "原因：" + errorText + "\r\n\r\n请检查打印机后，再点击“打印勾选”重试剩余行。";
                SetStatus("打印中断：已成功 " + doneRowsAll.ToString(CultureInfo.InvariantCulture) + " 行，" +
                          doneCopiesAll.ToString("N0", CultureInfo.InvariantCulture) + " 张");
                if (showPopups)
                {
                    Localization.ShowMessageBox(this, m, "打印中断", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            };
            w.RunWorkerAsync(ctx);
            ApplyBusyUi();
        }

        private RowData GetCurrentPreviewRow()
        {
            if (_data == null || _grid == null || _grid.CurrentRow == null) return null;
            int gi = _grid.CurrentRow.Index;
            if (gi < 0 || gi >= _visibleRows.Count) return null;
            int di = _visibleRows[gi];
            if (di < 0 || di >= _data.Rows.Count) return null;
            return _data.Rows[di];
        }

        private void OnTestPrintClick(object sender, EventArgs e)
        {
            if (_printing || _loadingExcel || _openingTemplate || _printerDefaultsLoading) return;
            if (!EnsureActivated())
            {
                LogBlockedPrint("软件尚未激活。");
                return;
            }
            RowData row = GetCurrentPreviewRow();
            string printer = GetSelectedPrinterName();
            if (row == null || string.IsNullOrEmpty(printer) ||
                string.IsNullOrEmpty(_templatePath) || !File.Exists(_templatePath) ||
                string.IsNullOrEmpty(_loadedTemplate) || _loadedTemplate != _templatePath)
            {
                SetStatus("当前无法试打：请确认模板、当前预览行和打印机。");
                return;
            }

            List<TemplateField> fields = BuildFieldsForRow(row);
            PrintItem item = new PrintItem();
            item.Row = row;
            item.Copies = 1;
            item.UsedDefault = false;
            List<PrintItem> items = new List<PrintItem>();
            items.Add(item);

            PrintContext ctx = new PrintContext();
            ctx.Template = _templatePath;
            ctx.Printer = printer;
            ctx.Items = items;
            ctx.TotalCopies = 1;
            ctx.ExcelPath = _settings.ExcelPath;
            ctx.SheetName = _data == null ? "" : (_data.SheetName ?? "");
            ctx.IsTest = true;

            _printCancelRequested = false;
            _printing = true;
            if (_previewTimer != null) _previewTimer.Stop();
            _previewRequested++;
            _previewPending = false;
            _previewHoldAfterPrint = false;
            ApplyBusyUi();
            _progress.Style = ProgressBarStyle.Continuous;
            _progress.Maximum = 100;
            _progress.Value = 0;
            SetStatus("正在试打当前预览行（1 份、1 张）…");

            BackgroundWorker w = new BackgroundWorker();
            w.DoWork += delegate(object s, DoWorkEventArgs ev)
            {
                PrintContext c = (PrintContext)ev.Argument;
                PrintResult result = new PrintResult();
                result.TotalRows = 1;
                result.TotalCopies = 1;
                try
                {
                    PrintAttempt attempt = _bridge.Print(c.Template, c.Printer, fields, 1);
                    if (attempt == null)
                    {
                        throw new BridgeException("BarTender 打印调用没有返回任务状态。");
                    }
                    if (attempt.WatcherAvailable)
                    {
                        if (!attempt.JobObserved)
                        {
                            throw new BridgeException("Windows 打印队列中没有检测到新的打印任务（BarTender PrintOut 返回 " +
                                                      attempt.PrintOutCode + "）。请检查打印机驱动、连接和队列状态。");
                        }
                    }
                    else
                    {
                        result.QueueVerificationUnavailable = true;
                        AppPaths.Log("Test print job watcher unavailable for printer: " + c.Printer);
                    }
                    result.CompletedRows = 1;
                    result.CompletedCopies = 1;
                    result.Success = true;
                }
                catch (Exception ex)
                {
                    result.Success = false;
                    result.Error = ex.Message;
                    result.FailedSourceRow = row.SourceRowIndex;
                    AppPaths.Log("Test print error: " + ex);
                }
                ev.Result = result;
            };
            w.RunWorkerCompleted += delegate(object s, RunWorkerCompletedEventArgs ev)
            {
                _printing = false;
                _progress.Visible = false;
                PrintResult res = ev.Result as PrintResult;
                string outcome;
                string errorText = "";
                if (ev.Error != null)
                {
                    outcome = "失败";
                    errorText = ev.Error.Message;
                }
                else if (res == null)
                {
                    outcome = "失败";
                    errorText = "打印任务没有返回结果。";
                }
                else if (!res.Success)
                {
                    outcome = "失败";
                    errorText = res.Error ?? "";
                }
                else
                {
                    outcome = "成功";
                }
                WritePrintLog(ctx, res, outcome, errorText);
                _printCancelRequested = false;
                _previewPending = false;
                if (_closing || this.IsDisposed) return;
                ApplyBusyUi();
                if (outcome != "成功")
                {
                    string fail = (errorText ?? "").Replace("\r", " ").Replace("\n", " ");
                    SetStatus("试打失败：Excel 第 " + row.SourceRowIndex + " 行 — " + fail);
                }
                else if (res != null && res.QueueVerificationUnavailable)
                {
                    SetStatus("试打完成：Excel 第 " + row.SourceRowIndex + " 行 / 1 张（未能由队列确认，请检查出纸）");
                }
                else
                {
                    SetStatus("试打完成：Excel 第 " + row.SourceRowIndex + " 行 / 1 张");
                }
            };
            w.RunWorkerAsync(ctx);
            ApplyBusyUi();
        }

        private string GetSelectedPrinterName()
        {
            if (_cmbPrinter == null || _cmbPrinter.SelectedItem == null) return "";
            return _cmbPrinter.SelectedItem.ToString() ?? "";
        }

        private void BlockPrint(string reason)
        {
            if (string.IsNullOrEmpty(reason)) reason = "打印前检查未通过。";
            string compact = reason.Replace("\r", " ").Replace("\n", " ").Trim();
            while (compact.Contains("  ")) compact = compact.Replace("  ", " ");
            if (compact.Length > 220) compact = compact.Substring(0, 220) + "…";
            SetStatus("打印已阻止：" + compact);
            AppPaths.Log("Print blocked: " + reason.Replace("\r", " ").Replace("\n", " "));
            LogBlockedPrint(reason);
            if (_popupPolicy != PrintPopupPolicy.None)
            {
                Localization.ShowMessageBox(this, reason, "无法打印", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private List<PrintItem> BuildPrintItems(out int fallbackRows, out long totalCopies)
        {
            fallbackRows = 0;
            totalCopies = 0;
            List<PrintItem> items = new List<PrintItem>();
            if (_data == null) return items;
            for (int i = 0; i < _data.Rows.Count; i++)
            {
                RowData row = _data.Rows[i];
                if (row == null || !row.Checked) continue;
                bool usedDefault;
                string raw;
                int copies = GetEffectiveCopies(row, out usedDefault, out raw);
                if (usedDefault) fallbackRows++;
                PrintItem it = new PrintItem();
                it.Row = row;
                it.Copies = copies;
                it.SerialCount = GetSerialCount(row);
                it.UsedDefault = usedDefault;
                items.Add(it);
                totalCopies += (long)copies * it.SerialCount;
            }
            return items;
        }

        private string BuildInvalidPrintCountBlockMessage()
        {
            if (_data == null) return "";
            List<string> lines = new List<string>();
            int total = 0;
            for (int i = 0; i < _data.Rows.Count; i++)
            {
                RowData row = _data.Rows[i];
                if (row == null || !row.Checked) continue;
                bool valid = false;
                if (_printCountCol >= 0 && row.Values != null && _printCountCol < row.Values.Length)
                {
                    int parsed;
                    valid = TryParseCopies(row.Values[_printCountCol] ?? "", out parsed);
                }
                if (valid) continue;
                total++;
                if (lines.Count < 20)
                {
                    lines.Add("第 " + row.SourceRowIndex + " 行未填写有效打印份数");
                }
            }
            if (total == 0) return "";
            StringBuilder sb = new StringBuilder();
            sb.Append("打印前检查未通过：\r\n");
            sb.Append(string.Join("\r\n", lines.ToArray()));
            if (total > lines.Count) sb.Append("\r\n……共 " + total + " 行未填写有效打印份数。");
            sb.Append("\r\n请填写有效打印份数，或在左上角启用默认打印份数。");
            return sb.ToString();
        }

        private string BuildMissingDataSourceWarning(List<PrintItem> items)
        {
            if (items == null || items.Count == 0 || _data == null || _requiredSourceColumns.Count == 0) return "";
            List<int> cols = new List<int>(_requiredSourceColumns);
            cols.Sort();
            List<string> lines = new List<string>();
            int total = 0;
            for (int i = 0; i < items.Count; i++)
            {
                RowData row = items[i] == null ? null : items[i].Row;
                if (row == null) continue;
                List<string> missing = new List<string>();
                for (int c = 0; c < cols.Count; c++)
                {
                    int ci = cols[c];
                    if (!IsMissingRequiredSourceCell(row, ci)) continue;
                    string name = (ci >= 0 && ci < _data.Columns.Length) ? (_data.Columns[ci] ?? "") : "";
                    missing.Add(string.IsNullOrEmpty(name) ? ("第 " + (ci + 1) + " 列") : name);
                }
                if (missing.Count == 0) continue;
                total++;
                if (lines.Count < 20)
                {
                    lines.Add("第 " + row.SourceRowIndex + " 行：" + string.Join("、", missing.ToArray()));
                }
            }
            if (total == 0) return "";
            StringBuilder sb = new StringBuilder();
            sb.Append("以下已勾选行存在未填写的模板数据源：\r\n");
            sb.Append(string.Join("\r\n", lines.ToArray()));
            if (total > lines.Count) sb.Append("\r\n……共 " + total + " 行存在未填写数据。");
            sb.Append("\r\n\r\n是否仍要打印？");
            return sb.ToString();
        }

        private List<KeyValuePair<string, int>> BuildPrintFieldMap(List<string> missingFields)
        {
            List<KeyValuePair<string, int>> fieldMap = new List<KeyValuePair<string, int>>();
            if (missingFields == null) missingFields = new List<string>();
            missingFields.Clear();
            if (string.IsNullOrEmpty(_templatePath)) return fieldMap;
            Dictionary<string, string> map = _settings.GetMapping(_templatePath);
            for (int i = 0; i < _templateFields.Count; i++)
            {
                string field = _templateFields[i];
                if (_unusedTemplateFields.Contains(field)) continue;
                string colName;
                int ci;
                if (map.TryGetValue(field, out colName) && !string.IsNullOrEmpty(colName) &&
                    _columnIndex.TryGetValue(colName, out ci))
                {
                    fieldMap.Add(new KeyValuePair<string, int>(field, ci));
                }
                else
                {
                    missingFields.Add(field);
                }
            }
            return fieldMap;
        }

        private string BuildPrintSignature(string template, string printer, List<PrintItem> items)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append(template ?? "").Append('|').Append(printer ?? "").Append('|');
            sb.Append(_settings.ExcelPath ?? "").Append('|').Append(_settings.SheetName ?? "").Append('|');
            for (int i = 0; i < items.Count; i++)
            {
                sb.Append(items[i].Row.SourceRowIndex).Append(':').Append(items[i].Copies).Append('x').Append(items[i].SerialCount).Append(';');
            }
            return sb.ToString();
        }

        private static string JoinSourceRows(List<PrintItem> items)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < items.Count; i++)
            {
                if (i > 0) sb.Append("; ");
                sb.Append(items[i].Row.SourceRowIndex);
            }
            return sb.ToString();
        }

        private static string JoinRowCopies(List<PrintItem> items)
        {
            StringBuilder sb = new StringBuilder();
            for (int i = 0; i < items.Count; i++)
            {
                if (i > 0) sb.Append("; ");
                sb.Append(items[i].Copies);
                if (items[i].UsedDefault) sb.Append("(默认)");
                if (items[i].SerialCount > 1) sb.Append('x').Append(items[i].SerialCount);
            }
            return sb.ToString();
        }

        private void LogBlockedPrint(string reason)
        {
            try
            {
                int fallback;
                long total;
                List<PrintItem> items = BuildPrintItems(out fallback, out total);
                PrintLogEntry e = new PrintLogEntry();
                e.Operator = Environment.UserName;
                e.Template = string.IsNullOrEmpty(_templatePath) ? "" : Path.GetFileName(_templatePath);
                e.TemplatePath = _templatePath ?? "";
                e.ExcelPath = _settings.ExcelPath ?? "";
                e.Sheet = _data == null ? "" : (_data.SheetName ?? "");
                e.Printer = GetSelectedPrinterName();
                e.SelectedRows = JoinSourceRows(items);
                e.RowCopies = JoinRowCopies(items);
                e.TotalRows = items.Count;
                e.TotalCopies = total;
                e.Result = "校验未通过";
                e.Error = reason ?? "";
                e.Customer = _managedCustomerName;
                e.CustomerCode = _managedCustomerCode;
                e.Scheme = _managedSchemeName;
                PrintLog.Write(e);
            }
            catch (Exception ex)
            {
                AppPaths.Log("写入校验失败日志出错: " + ex.Message);
            }
        }

        private void WritePrintLog(PrintContext ctx, PrintResult res, string outcome, string error)
        {
            try
            {
                PrintLogEntry e = new PrintLogEntry();
                e.Operator = Environment.UserName;
                e.Template = string.IsNullOrEmpty(ctx.Template) ? "" : Path.GetFileName(ctx.Template);
                e.TemplatePath = ctx.Template ?? "";
                e.ExcelPath = ctx.ExcelPath ?? "";
                e.Sheet = ctx.SheetName ?? "";
                e.Printer = ctx.Printer ?? "";
                e.SelectedRows = JoinSourceRows(ctx.Items);
                e.RowCopies = JoinRowCopies(ctx.Items);
                e.TotalRows = ctx.Items == null ? 0 : ctx.Items.Count;
                e.TotalCopies = ctx.TotalCopies;
                e.CompletedRows = res == null ? 0 : res.CompletedRows;
                e.CompletedCopies = res == null ? 0 : res.CompletedCopies;
                e.Result = ctx.IsTest ? "试打-" + (outcome ?? "") : (outcome ?? "");
                e.Error = error ?? "";
                e.Customer = _managedCustomerName;
                e.CustomerCode = _managedCustomerCode;
                e.Scheme = _managedSchemeName;
                PrintLog.Write(e);
            }
            catch (Exception ex)
            {
                AppPaths.Log("写入打印日志出错: " + ex.Message);
            }
        }

        private void SetPrinterStatusLabel(PrinterStatusInfo info)
        {
            if (_lblPrinterStatus == null) return;
            if (info == null)
            {
                _lblPrinterStatus.Text = "状态：无法读取";
                _lblPrinterStatus.ForeColor = Color.FromArgb(190, 55, 45);
                if (_tip != null) _tip.SetToolTip(_lblPrinterStatus, "无法读取打印机状态。");
                return;
            }
            _lblPrinterStatus.Text = "状态：" + info.Display;
            _lblPrinterStatus.ForeColor = info.DisplayColor;
            string tip = "打印机：" + (string.IsNullOrEmpty(info.PrinterName) ? "(未选择)" : info.PrinterName);
            if (!string.IsNullOrEmpty(info.Detail)) tip += "\r\n" + info.Detail;
            if (info.QueryFailed && !string.IsNullOrEmpty(info.QueryError)) tip += "\r\n" + info.QueryError;
            if (_tip != null) _tip.SetToolTip(_lblPrinterStatus, tip);
        }

        private static int ParseCopies(string raw)
        {
            if (raw == null) return 0;
            string s = raw.Trim();
            if (s.Length == 0) return 0;
            int v;
            if (int.TryParse(s, NumberStyles.Integer, CultureInfo.InvariantCulture, out v))
            {
                return v > 0 ? v : 0;
            }
            double d;
            if (double.TryParse(s, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out d))
            {
                if (d >= 1 && d <= int.MaxValue && Math.Abs(d - Math.Round(d)) < 1e-9)
                {
                    return (int)Math.Round(d);
                }
            }
            return 0;
        }

        // ============================================================
        // state / status helpers
        // ============================================================

        private void SetStatus(string text)
        {
            if (_statusLabel != null && !this.IsDisposed) _statusLabel.Text = text;
        }

        private void ApplyBusyUi()
        {
            if (this.IsDisposed) return;
            bool busy = _loadingExcel || _openingTemplate || _printing || _printerDefaultsLoading;
            _progress.Visible = busy;
            if (_printing)
            {
                _progress.Style = ProgressBarStyle.Continuous;
            }
            else if (busy)
            {
                _progress.Style = ProgressBarStyle.Marquee;
            }
            RefreshControlStates();
        }

        private void RefreshControlStates()
        {
            if (this.IsDisposed) return;
            bool busy = _loadingExcel || _openingTemplate || _printing || _printerDefaultsLoading;
            bool hasData = _data != null && _data.Rows.Count > 0;
            bool hasTemplateFields = _templateFields.Count > 0;
            bool templateOpened = !string.IsNullOrEmpty(_loadedTemplate) && _loadedTemplate == _templatePath && !_openingTemplate;
            bool excelExists = false;
            try { excelExists = !string.IsNullOrEmpty(_settings.ExcelPath) && File.Exists(_settings.ExcelPath); } catch { }
            bool templateExists = false;
            try { templateExists = !string.IsNullOrEmpty(_templatePath) && File.Exists(_templatePath); } catch { }

            _btnOpenExcel.Enabled = !busy;
            _btnOpenExcelExternal.Enabled = !busy && excelExists;
            _btnReloadExcel.Enabled = !busy && excelExists;
            _lblExcelPath.Enabled = true;
            _cmbSheet.Enabled = !busy && _cmbSheet.Items.Count > 0;
            _cmbSearchColumn.Enabled = !busy && _data != null;
            _txtSearch.Enabled = !busy && _data != null;
            _btnClearSearch.Enabled = !busy && _data != null;
            _btnSelectAll.Enabled = !busy && hasData && _visibleRows.Count > 0 && _multiSelectMode;
            _btnSelectNone.Enabled = !busy && hasData && _multiSelectMode;
            if (_btnSettings != null) _btnSettings.Enabled = !busy;
            _grid.Enabled = !busy;
            _cmbTemplate.Enabled = !busy;
            _btnBrowseTemplate.Enabled = !busy;
            _btnOpenTemplateExternal.Enabled = !busy && templateExists;
            _cmbPrinter.Enabled = !busy;
            _cmbSpeed.Enabled = !busy && _currentPrinterIsZebra;
            _cmbDensity.Enabled = !busy && _currentPrinterIsZebra;
            _numDefaultCopies.Enabled = !busy && _defaultCopiesEnabled;
            _btnDefaultCopiesToggle.Enabled = !busy;
            _btnColumns.Enabled = !busy && _data != null;
            _btnZoomIn.Enabled = !_printing && _previewImage != null;
            _btnZoomOut.Enabled = !_printing && _previewImage != null;
            _btnZoomFit.Enabled = !_printing && _previewImage != null;
            UpdateZoomAspectButton();
            _btnMapping.Enabled = !busy && hasTemplateFields;
            _btnMappingDetail.Enabled = !busy && templateOpened;
            _btnRefreshPreview.Enabled = !busy && !string.IsNullOrEmpty(_templatePath);
            bool canPrint = !busy && _selectedCount > 0;
            _btnPrint.Enabled = canPrint;
            _btnPrint.BackColor = canPrint ? Accent : Color.FromArgb(186, 197, 208);
            _btnPrint.ForeColor = canPrint ? Color.White : Color.FromArgb(244, 247, 250);
            _btnPrint.Cursor = canPrint ? Cursors.Hand : Cursors.Default;
            if (_btnTestPrint != null)
            {
                _btnTestPrint.Enabled = !busy && templateExists && templateOpened &&
                                        !string.IsNullOrEmpty(GetSelectedPrinterName()) &&
                                        GetCurrentPreviewRow() != null;
            }
            _btnStopPrint.Visible = _printing;
            _btnStopPrint.Enabled = _printing && !_printCancelRequested;
            _btnActivate.Enabled = !_printing;
            _btnHelp.Enabled = true;
        }

        private void SaveSettings()
        {
            try
            {
                SettingsStore.Save(_settings, _settingsFilePath);
            }
            catch (Exception ex)
            {
                AppPaths.Log("保存设置失败: " + ex.Message);
            }
        }

        // ============================================================
        // closing
        // ============================================================

        private void OnFormClosing(object sender, FormClosingEventArgs e)
        {
            if (_printing)
            {
                Localization.ShowMessageBox(this, "正在打印，请等打印完成后再关闭。", AppInfo.Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                e.Cancel = true;
                return;
            }
            _closing = true;
            try
            {
                if (_layoutSaveTimer != null) _layoutSaveTimer.Stop();
                CaptureColumnLayout();
                if (!_embeddedWorkspace)
                {
                    Rectangle b = this.WindowState == FormWindowState.Normal ? this.Bounds : this.RestoreBounds;
                    _settings.WindowBounds = b.X + "," + b.Y + "," + b.Width + "," + b.Height;
                    if (_mainSplit != null && !_mainSplit.IsDisposed && _mainSplit.SplitterDistance > 0)
                    {
                        _settings.MainSplitHeight = _mainSplit.SplitterDistance;
                    }
                    if (_topSplit != null && !_topSplit.IsDisposed && _topSplit.SplitterDistance > 0)
                    {
                        _settings.TopSplitWidth = _topSplit.SplitterDistance;
                    }
                }
                _settings.TemplatePath = _templatePath;
                SettingsStore.Save(_settings, _settingsFilePath);
            }
            catch (Exception ex)
            {
                AppPaths.Log("关闭时保存设置失败: " + ex.Message);
            }
        }

        private void OnFormClosed(object sender, FormClosedEventArgs e)
        {
            CloseFloatingDataOnShutdown();
            CloseFloatingSettingsOnShutdown();
            CloseFloatingPrintOnShutdown();
            CloseFloatingPreviewOnShutdown();
            if (_searchTimer != null) { _searchTimer.Stop(); _searchTimer.Dispose(); }
            if (_previewTimer != null) { _previewTimer.Stop(); _previewTimer.Dispose(); }
            if (_layoutSaveTimer != null) { _layoutSaveTimer.Stop(); _layoutSaveTimer.Dispose(); }
            if (_uiTimer != null) { _uiTimer.Stop(); _uiTimer.Dispose(); }
            if (_previewImage != null)
            {
                try { _previewImage.Dispose(); } catch { }
                _previewImage = null;
            }
            BarTenderBridge closingBridge = _bridge;
            if (closingBridge != null)
            {
                if (_embeddedWorkspace)
                {
                    // Dispose on a worker thread so returning to the template
                    // page does not wait for the hidden BarTender process to
                    // exit.  Each bridge owns a unique directory now, so this
                    // cannot race with a newly opened workspace bridge.
                    try
                    {
                        System.Threading.ThreadPool.QueueUserWorkItem(delegate
                        {
                            try { closingBridge.Dispose(); } catch { }
                        });
                    }
                    catch { try { closingBridge.Dispose(); } catch { } }
                }
                else
                {
                    try { closingBridge.Dispose(); } catch { }
                }
            }
            // In the integrated shell the bridge folder is shared with the
            // manager's preview dialog.  The old standalone behaviour deleted
            // it here, which made every later preview fail with "找不到桥接
            // 脚本" after simply visiting and leaving a print workspace.
            // Embedded workspaces leave the folder alone; standalone mode can
            // keep its original cleanup.
            if (!_embeddedWorkspace)
            {
                try { Directory.Delete(AppPaths.BridgeDir, true); } catch { }
            }
        }
    }
}
