using System;
using System.Drawing;
using System.Windows.Forms;

namespace LabelTool
{
    public class ActivationForm : Form
    {
        private TextBox txtMachine;
        private TextBox txtCode;
        private Label lblStatus;
        private Button btnCopy;
        private Button btnActivate;
        private Button btnClose;

        public string LicenseCode { get; private set; }

        public ActivationForm()
        {
            this.Text = "软件激活 / 本机机器码";
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ShowInTaskbar = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.ClientSize = new Size(620, 430);
            this.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            this.AutoScaleMode = AutoScaleMode.None;
            try { this.Icon = AppIcon.Get(); } catch { }

            Label title = new Label();
            title.Text = "激活" + AppInfo.Title;
            title.Font = new Font(this.Font.FontFamily, 13F, FontStyle.Bold);
            title.AutoSize = true;
            title.Location = new Point(20, 16);
            this.Controls.Add(title);

            Label desc = new Label();
            desc.Text = "步骤：1）点「复制机器码」发给供应商；2）收到激活码后粘贴到下方；3）点「激活」。";
            desc.AutoSize = true;
            desc.ForeColor = Color.FromArgb(85, 85, 85);
            desc.Location = new Point(22, 52);
            this.Controls.Add(desc);

            Label lm = new Label();
            lm.Text = "本机机器码（复制后发给供应商）";
            lm.AutoSize = true;
            lm.Location = new Point(22, 86);
            this.Controls.Add(lm);

            txtMachine = new TextBox();
            txtMachine.ReadOnly = true;
            txtMachine.Location = new Point(22, 108);
            txtMachine.Size = new Size(470, 26);
            txtMachine.Font = new Font("Consolas", 13F, FontStyle.Bold, GraphicsUnit.Point);
            txtMachine.BackColor = Color.FromArgb(246, 248, 250);
            this.Controls.Add(txtMachine);

            btnCopy = new Button();
            btnCopy.Text = "复制机器码";
            btnCopy.Location = new Point(500, 106);
            btnCopy.Size = new Size(96, 30);
            btnCopy.Font = new Font(this.Font, FontStyle.Bold);
            btnCopy.Click += new EventHandler(btnCopy_Click);
            this.Controls.Add(btnCopy);

            lblStatus = new Label();
            lblStatus.AutoSize = false;
            lblStatus.Location = new Point(22, 142);
            lblStatus.Size = new Size(574, 22);
            lblStatus.ForeColor = Color.FromArgb(120, 120, 120);
            this.Controls.Add(lblStatus);

            Label lc = new Label();
            lc.Text = "激活码";
            lc.AutoSize = true;
            lc.Location = new Point(22, 174);
            this.Controls.Add(lc);

            txtCode = new TextBox();
            txtCode.Multiline = true;
            txtCode.ScrollBars = ScrollBars.Vertical;
            txtCode.WordWrap = true;
            txtCode.Location = new Point(22, 196);
            txtCode.Size = new Size(574, 140);
            txtCode.Font = new Font("Consolas", 9F, FontStyle.Regular, GraphicsUnit.Point);
            this.Controls.Add(txtCode);

            btnActivate = new Button();
            btnActivate.Text = "激活";
            btnActivate.Location = new Point(410, 354);
            btnActivate.Size = new Size(90, 34);
            btnActivate.Click += new EventHandler(btnActivate_Click);
            this.Controls.Add(btnActivate);

            btnClose = new Button();
            btnClose.Text = "关闭";
            btnClose.Location = new Point(506, 354);
            btnClose.Size = new Size(90, 34);
            btnClose.DialogResult = DialogResult.Cancel;
            this.Controls.Add(btnClose);

            Label note = new Label();
            note.Text = "激活码与这台电脑绑定；更换硬件或重装系统后需要重新获取激活码。";
            note.AutoSize = true;
            note.ForeColor = Color.FromArgb(140, 140, 140);
            note.Location = new Point(22, 400);
            this.Controls.Add(note);

            this.AcceptButton = btnActivate;
            this.CancelButton = btnClose;
            this.Shown += new EventHandler(OnShownForm);
        }

        private void OnShownForm(object sender, EventArgs e)
        {
            try
            {
                if (txtMachine != null && txtMachine.TextLength > 0)
                {
                    txtMachine.Focus();
                    txtMachine.SelectAll();
                }
            }
            catch { }
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            try
            {
                txtMachine.Text = LicenseService.GetMachineCode();
            }
            catch (Exception ex)
            {
                txtMachine.Text = "(获取失败)";
                lblStatus.Text = ex.Message;
                lblStatus.ForeColor = Color.Firebrick;
            }

            LicenseInfo info = LicenseService.LoadSavedLicense();
            if (info.Valid)
            {
                lblStatus.Text = info.Expiry.HasValue
                    ? "当前状态：已激活（有效期至 " + info.Expiry.Value.ToString("yyyy-MM-dd") + "）"
                    : "当前状态：已激活（永久有效）";
                lblStatus.ForeColor = Color.FromArgb(0, 130, 70);
            }
            else
            {
                lblStatus.Text = "当前状态：未激活" + (string.IsNullOrEmpty(info.Error) || info.Error == "未激活" ? "" : "（" + info.Error + "）");
                lblStatus.ForeColor = Color.Firebrick;
            }
        }

        private void btnCopy_Click(object sender, EventArgs e)
        {
            try
            {
                Clipboard.SetText(txtMachine.Text);
                lblStatus.Text = "机器码已复制到剪贴板，请发给供应商。";
                lblStatus.ForeColor = Color.FromArgb(0, 130, 70);
                AppPaths.Log("机器码已复制到剪贴板。");
            }
            catch { }
        }

        private void btnActivate_Click(object sender, EventArgs e)
        {
            string code = txtCode.Text == null ? "" : txtCode.Text.Trim();
            if (code.Length == 0)
            {
                lblStatus.Text = "请先粘贴激活码。";
                lblStatus.ForeColor = Color.Firebrick;
                return;
            }
            LicenseInfo info = LicenseService.Validate(code);
            if (!info.Valid)
            {
                lblStatus.Text = "激活失败：" + info.Error;
                lblStatus.ForeColor = Color.Firebrick;
                return;
            }
            try
            {
                LicenseService.SaveLicense(code);
            }
            catch (Exception ex)
            {
                lblStatus.Text = "激活码有效，但保存失败：" + ex.Message;
                lblStatus.ForeColor = Color.Firebrick;
                return;
            }
            LicenseCode = code;
            Localization.ShowMessageBox(this, "激活成功！", "软件激活", MessageBoxButtons.OK, MessageBoxIcon.Information);
            this.DialogResult = DialogResult.OK;
            this.Close();
        }
    }
}
