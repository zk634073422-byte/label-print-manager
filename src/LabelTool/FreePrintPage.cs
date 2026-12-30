using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace LabelTool
{
    /// <summary>
    /// Standalone printing workspace for customers that have no saved scheme.
    /// It runs the same MainForm form against its own print-tool preferences
    /// (Config\free_print.xml) and never reads or writes a customer's scheme.
    /// </summary>
    public class FreePrintPage : ManagerPageBase
    {
        private MainForm _workspace;
        private Panel _body;
        private Panel _header;
        private Button _btnBack;
        private string _toolSettingsPath;

        public FreePrintPage(ManagerShellForm host) : base(host)
        {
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
            _btnBack = ManagerTheme.MakeButton("← 返回首页", true);
            _btnBack.Size = new Size(152, 36);
            _btnBack.Location = new Point(16, 11);
            _btnBack.Font = new Font("Microsoft YaHei UI", 10F, FontStyle.Bold, GraphicsUnit.Point);
            _btnBack.BackColor = ManagerTheme.Primary;
            _btnBack.ForeColor = Color.White;
            _btnBack.FlatAppearance.BorderSize = 0;
            _btnBack.FlatAppearance.MouseOverBackColor = ManagerTheme.PrimaryLight;
            _btnBack.FlatAppearance.MouseDownBackColor = Color.FromArgb(70, 85, 99);
            _btnBack.Click += delegate { if (Host != null) Host.Navigate("home"); };
            header.Controls.Add(_btnBack);

            Label title = ManagerTheme.MakeLabel("打印工具", new Font("Microsoft YaHei UI", 12F, FontStyle.Bold, GraphicsUnit.Point), ManagerTheme.TextPrimary);
            title.Location = new Point(192, 7);
            header.Controls.Add(title);
            Label hint = ManagerTheme.MakeLabel("无需客户和方案，直接选择 Excel 数据与 BarTender 模板即可临时打印。", ManagerTheme.FontSmall, ManagerTheme.TextMuted);
            hint.Location = new Point(194, 34);
            hint.AutoSize = false;
            hint.AutoEllipsis = true;
            hint.Size = new Size(800, 20);
            header.Controls.Add(hint);
            header.Resize += delegate
            {
                hint.Width = Math.Max(200, header.ClientSize.Width - 194 - 18);
            };
            _header = header;
        }

        private void BuildWorkspace()
        {
            // The free print tool keeps its own preferences separately from
            // every customer scheme.  It may remember its own Excel/template,
            // mapping, printer and column layout, but never writes a customer
            // scheme or the original business files.
            string cfg = AppPaths.ConfigDir;
            Directory.CreateDirectory(cfg);
            _toolSettingsPath = Path.Combine(cfg, "free_print.xml");
            if (!File.Exists(_toolSettingsPath)) SettingsStore.Save(new AppSettings(), _toolSettingsPath);
            _workspace = new MainForm(_toolSettingsPath, true);
            _workspace.TopLevel = false;
            _workspace.FormBorderStyle = FormBorderStyle.None;
            _workspace.Dock = DockStyle.Fill;
            _workspace.ShowInTaskbar = false;
            _workspace.ManagedSchemeId = "";
            _workspace.ManagedSchemeName = "临时打印（未绑定方案）";
            _workspace.ManagedCustomerName = "临时打印（未选择客户）";
            _workspace.ManagedCustomerCode = "";
            _body.Controls.Add(_workspace);
            _workspace.Show();
            Host.SetOperation("打印工具：请选择 Excel 数据和 BarTender 模板；不绑定客户和方案，不写回原文件。");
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
                    // Keep Config\free_print.xml: it is the print tool's own
                    // persistent preference profile, not a customer session.
                }
                catch { }
            }
            base.Dispose(disposing);
        }
    }
}
