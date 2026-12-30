using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace LabelTool
{
    /// <summary>
    /// Embeds the proven V1.0 print workspace (MainForm) inside the new shell.
    /// Each scheme gets its own AppSettings file, so all existing print rules
    /// continue to work while remembering their own data source, mapping,
    /// printer, column layout and popup preferences.
    /// </summary>
    public class WorkspacePage : ManagerPageBase
    {
        private readonly SchemeRecord _scheme;
        private readonly CustomerRecord _customer;
        private MainForm _workspace;
        private Panel _body;
        private Label _lblCustomer;
        private Label _lblTemplate;
        private Panel _header;
        private Button _btnBack;
        private Button _btnSwitch;
        private PillLabel _pillOverride;
        private Button _btnRestore;
        private Timer _overrideTimer;
        private bool _overrideVisible;
        private readonly string _defaultExcelPath = "";
        private readonly string _defaultTemplatePath = "";
        private string _sessionSettingsPath;

        public string SchemeId { get { return _scheme.Id; } }
        public string SchemeCustomerId { get { return _scheme.CustomerId; } }

        public WorkspacePage(ManagerShellForm host, SchemeRecord scheme) : base(host)
        {
            _scheme = scheme;
            _customer = ManagerStore.Data.FindCustomer(scheme.CustomerId);
            AppSettings initialSettings = ManagerStore.LoadSchemeSettings(scheme);
            _defaultExcelPath = initialSettings.ExcelPath ?? "";
            _defaultTemplatePath = initialSettings.TemplatePath ?? "";
            this.Padding = new Padding(0);
            BuildHeader();
            _body = new Panel();
            _body.Dock = DockStyle.Fill;
            _body.BackColor = ManagerTheme.PageBackground;
            _body.Margin = new Padding(0);
            _body.Padding = new Padding(0);
            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 1;
            root.RowCount = 2;
            root.Margin = new Padding(0);
            root.Padding = new Padding(0);
            root.BackColor = ManagerTheme.PageBackground;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 60F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            this.Controls.Add(root);
            root.Controls.Add(_header, 0, 0);
            root.Controls.Add(_body, 0, 1);
            BuildWorkspace();
            _overrideTimer = new Timer();
            _overrideTimer.Interval = 600;
            _overrideTimer.Tick += delegate { UpdateOverrideState(); };
            _overrideTimer.Start();
            UpdateOverrideState();
        }

        private void BuildHeader()
        {
            Panel header = new Panel();
            header.Dock = DockStyle.Fill;
            header.Height = 60;
            header.BackColor = ManagerTheme.Surface;
            header.Paint += delegate(object s, PaintEventArgs e)
            {
                using (Pen p = new Pen(ManagerTheme.Border)) e.Graphics.DrawLine(p, 0, header.Height - 1, header.Width, header.Height - 1);
            };
            // Prominent, left-aligned back action.  It was previously at the
            // far right with a white background and was easy to miss.
            _btnBack = ManagerTheme.MakeButton("← 返回模板选择", true);
            _btnBack.Size = new Size(172, 36);
            _btnBack.Location = new Point(16, 11);
            _btnBack.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold, GraphicsUnit.Point);
            _btnBack.BackColor = ManagerTheme.Primary;
            _btnBack.ForeColor = Color.White;
            _btnBack.FlatAppearance.BorderSize = 0;
            _btnBack.FlatAppearance.MouseOverBackColor = ManagerTheme.PrimaryLight;
            _btnBack.FlatAppearance.MouseDownBackColor = Color.FromArgb(70, 85, 99);
            _btnBack.Click += delegate { if (Host != null) Host.OpenCustomerById(_scheme.CustomerId); };
            header.Controls.Add(_btnBack);

            Label lc = ManagerTheme.MakeLabel("当前客户：", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            lc.Location = new Point(208, 21);
            header.Controls.Add(lc);
            _lblCustomer = ManagerTheme.MakeLabel((_customer == null ? "未命名客户" : _customer.Name) + "  ·  " + (_customer == null ? "" : _customer.Code),
                ManagerTheme.FontBold, ManagerTheme.TextPrimary);
            _lblCustomer.Location = new Point(272, 20);
            _lblCustomer.AutoSize = false;
            _lblCustomer.AutoEllipsis = true;
            _lblCustomer.Size = new Size(242, 24);
            header.Controls.Add(_lblCustomer);
            Label lt = ManagerTheme.MakeLabel("当前模板：", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            lt.Location = new Point(534, 21);
            header.Controls.Add(lt);
            _lblTemplate = ManagerTheme.MakeLabel(_scheme.Name, ManagerTheme.FontBold, ManagerTheme.TextPrimary);
            _lblTemplate.Location = new Point(600, 20);
            _lblTemplate.AutoSize = false;
            _lblTemplate.AutoEllipsis = true;
            _lblTemplate.Size = new Size(330, 24);
            header.Controls.Add(_lblTemplate);

            _btnSwitch = ManagerTheme.MakeButton("切换客户", false);
            _btnSwitch.Size = new Size(112, 34);
            _btnSwitch.Location = new Point(972, 13);
            _btnSwitch.Click += delegate { if (Host != null) Host.Navigate("home"); };
            header.Controls.Add(_btnSwitch);
            _pillOverride = new PillLabel("手动覆盖", ManagerTheme.WarningSoft, ManagerTheme.Warning);
            _pillOverride.Size = new Size(78, 22);
            _pillOverride.Visible = false;
            _pillOverride.Cursor = Cursors.Default;
            header.Controls.Add(_pillOverride);
            _btnRestore = ManagerTheme.MakeButton("恢复客户默认", false);
            _btnRestore.Size = new Size(122, 30);
            _btnRestore.Visible = false;
            _btnRestore.Click += delegate { if (Host != null) Host.ReloadWorkspace(_scheme); };
            header.Controls.Add(_btnRestore);
            _pillOverride.BringToFront();
            _btnRestore.BringToFront();
            header.Resize += delegate { LayoutHeaderActions(); };
            _header = header;
            LayoutHeaderActions();
        }

        private void LayoutHeaderActions()
        {
            if (_header == null || _btnSwitch == null) return;
            _btnSwitch.Location = new Point(Math.Max(460, _header.ClientSize.Width - 122), 13);
            int rightLimit = _btnSwitch.Left;
            if (_overrideVisible)
            {
                _btnRestore.Visible = true;
                _pillOverride.Visible = true;
                _btnRestore.Location = new Point(_btnSwitch.Left - 132, 15);
                _pillOverride.Location = new Point(_btnRestore.Left - 88, 19);
                rightLimit = _pillOverride.Left;
            }
            else
            {
                _btnRestore.Visible = false;
                _pillOverride.Visible = false;
            }
            int templateLeft = 600;
            _lblTemplate.Width = Math.Max(120, rightLimit - templateLeft - 18);
            _lblTemplate.Height = 24;
            _lblCustomer.Width = 242;
            _lblCustomer.Height = 24;
        }

        private void UpdateOverrideState()
        {
            if (_workspace == null || _workspace.IsDisposed) return;
            string currentExcel = (_workspace.CurrentExcelPath ?? "").Trim();
            string currentTemplate = (_workspace.CurrentTemplatePath ?? "").Trim();
            bool excelChanged = !string.Equals(currentExcel, (_defaultExcelPath ?? "").Trim(), StringComparison.OrdinalIgnoreCase);
            bool templateChanged = !string.Equals(currentTemplate, (_defaultTemplatePath ?? "").Trim(), StringComparison.OrdinalIgnoreCase);
            bool changed = excelChanged || templateChanged;
            if (changed != _overrideVisible)
            {
                _overrideVisible = changed;
                LayoutHeaderActions();
            }
        }

        private void BuildWorkspace()
        {
            string path = ManagerStore.SchemeSettingsPath(_scheme.Id);
            if (!File.Exists(path))
            {
                AppSettings settings = ManagerStore.LoadSchemeSettings(_scheme);
                ManagerStore.SaveSchemeSettings(_scheme, settings, true);
            }
            // The scheme file is the permanently saved customer configuration.
            // A print session runs on a disposable copy so that temporary UI
            // changes (checks, manual copies, sorting, dragging, hiding columns,
            // session-only overrides) never alter the customer's saved profile
            // and, above all, never touch the original Excel or template files.
            string sessionDir = Path.Combine(AppPaths.TmpDir, "sessions");
            Directory.CreateDirectory(sessionDir);
            _sessionSettingsPath = Path.Combine(sessionDir, _scheme.Id + "_" + Guid.NewGuid().ToString("N") + ".xml");
            File.Copy(path, _sessionSettingsPath, true);
            _workspace = new MainForm(_sessionSettingsPath, true);
            _workspace.TopLevel = false;
            _workspace.FormBorderStyle = FormBorderStyle.None;
            _workspace.Dock = DockStyle.Fill;
            _workspace.ShowInTaskbar = false;
            _workspace.ManagedSchemeId = _scheme.Id;
            _workspace.ManagedSchemeName = _scheme.Name;
            _workspace.ManagedCustomerName = _customer == null ? "" : _customer.Name;
            _workspace.ManagedCustomerCode = _customer == null ? "" : _customer.Code;
            _body.Controls.Add(_workspace);
            _workspace.Show();
            Host.SetOperation("已加载客户「" + (_customer == null ? "" : _customer.Name) + "」的方案「" + _scheme.Name + "」；Excel / 模板只读，不写回原文件。");
        }

        public override void RefreshPage()
        {
            if (_workspace != null && !_workspace.IsDisposed) _workspace.Focus();
        }

        public bool ConfirmLeave()
        {
            if (_workspace == null || _workspace.IsDisposed) return true;
            if (_workspace.IsPrintingNow)
            {
                Localization.ShowMessageBox(this, "正在打印，请先等待打印完成或点击“停止”。", AppInfo.Title, MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }
            if (_workspace.HasCheckedRows)
            {
                _workspace.DiscardCheckedRows();
            }
            return true;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_overrideTimer != null)
                {
                    _overrideTimer.Stop();
                    _overrideTimer.Dispose();
                    _overrideTimer = null;
                }
                try
                {
                    if (_workspace != null && !_workspace.IsDisposed)
                    {
                        _workspace.Close();
                        _workspace.Dispose();
                    }
                }
                catch { }
                _workspace = null;
                try
                {
                    if (Host != null) Host.RefreshSystemStatus();
                }
                catch { }
                try
                {
                    if (!string.IsNullOrEmpty(_sessionSettingsPath) && File.Exists(_sessionSettingsPath))
                        File.Delete(_sessionSettingsPath);
                }
                catch { }
            }
            base.Dispose(disposing);
        }
    }
}
