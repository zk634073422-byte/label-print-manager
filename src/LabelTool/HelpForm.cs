using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Text;
using System.Windows.Forms;

namespace LabelTool
{
    public class HelpForm : Form
    {
        private TextBox txtHelp;
        private Image _qrImage;

        public HelpForm()
        {
            this.Text = "帮助说明";
            this.StartPosition = FormStartPosition.CenterParent;
            this.ClientSize = new Size(980, 680);
            this.MinimumSize = new Size(760, 500);
            this.Font = new Font("Microsoft YaHei UI", 9F, FontStyle.Regular, GraphicsUnit.Point);
            this.BackColor = Color.FromArgb(243, 245, 248);
            try { this.Icon = AppIcon.Get(); } catch { }

            TableLayoutPanel root = new TableLayoutPanel();
            root.Dock = DockStyle.Fill;
            root.ColumnCount = 2;
            root.RowCount = 2;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 254F));
            root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            root.RowStyles.Add(new RowStyle(SizeType.Absolute, 52F));
            root.Margin = new Padding(0);
            root.Padding = new Padding(10);
            root.BackColor = this.BackColor;
            this.Controls.Add(root);

            txtHelp = new TextBox();
            txtHelp.Dock = DockStyle.Fill;
            txtHelp.Multiline = true;
            txtHelp.ReadOnly = true;
            txtHelp.ScrollBars = ScrollBars.Both;
            txtHelp.WordWrap = true;
            txtHelp.BackColor = Color.White;
            txtHelp.Font = new Font("Microsoft YaHei UI", 9.5F, FontStyle.Regular, GraphicsUnit.Point);
            txtHelp.Margin = new Padding(0, 0, 10, 8);
            root.Controls.Add(txtHelp, 0, 0);

            FlowLayoutPanel contact = BuildContactPanel();
            contact.Dock = DockStyle.Fill;
            contact.Margin = new Padding(0, 0, 0, 8);
            root.Controls.Add(contact, 1, 0);

            FlowLayoutPanel buttons = new FlowLayoutPanel();
            buttons.Dock = DockStyle.Fill;
            buttons.FlowDirection = FlowDirection.RightToLeft;
            buttons.WrapContents = false;
            buttons.Margin = new Padding(0);
            buttons.Padding = new Padding(0, 6, 0, 0);
            root.Controls.Add(buttons, 0, 1);
            root.SetColumnSpan(buttons, 2);

            Button btnClose = new Button();
            btnClose.Text = "关闭";
            btnClose.Size = new Size(88, 32);
            btnClose.Margin = new Padding(8, 0, 0, 0);
            btnClose.DialogResult = DialogResult.Cancel;
            buttons.Controls.Add(btnClose);

            Button btnOpen = new Button();
            btnOpen.Text = "打开使用说明文件";
            btnOpen.Size = new Size(148, 32);
            btnOpen.Margin = new Padding(0);
            btnOpen.Click += new EventHandler(btnOpen_Click);
            buttons.Controls.Add(btnOpen);

            this.AcceptButton = btnClose;
            this.CancelButton = btnClose;
        }

        private FlowLayoutPanel BuildContactPanel()
        {
            FlowLayoutPanel p = new FlowLayoutPanel();
            p.FlowDirection = FlowDirection.TopDown;
            p.WrapContents = false;
            p.AutoScroll = true;
            p.BackColor = Color.White;
            p.Padding = new Padding(14, 12, 14, 12);

            Label title = new Label();
            title.Text = "联系方式";
            title.AutoSize = true;
            title.Font = new Font(this.Font.FontFamily, 12F, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(40, 47, 57);
            title.Margin = new Padding(0, 0, 0, 4);
            p.Controls.Add(title);

            Label intro = new Label();
            intro.Text = "激活、换机、售后支持请联系：";
            intro.AutoSize = true;
            intro.ForeColor = Color.FromArgb(105, 114, 126);
            intro.Margin = new Padding(0, 0, 0, 10);
            p.Controls.Add(intro);

            Label emailCaption = new Label();
            emailCaption.Text = "邮箱";
            emailCaption.AutoSize = true;
            emailCaption.ForeColor = Color.FromArgb(105, 114, 126);
            emailCaption.Margin = new Padding(0, 0, 0, 0);
            p.Controls.Add(emailCaption);

            LinkLabel emailLink = new LinkLabel();
            emailLink.Text = "your-email@example.com";
            emailLink.AutoSize = true;
            emailLink.Font = new Font(this.Font.FontFamily, 10.5F, FontStyle.Bold);
            emailLink.LinkColor = Color.FromArgb(0, 112, 204);
            emailLink.ActiveLinkColor = Color.FromArgb(0, 80, 160);
            emailLink.Margin = new Padding(0, 2, 0, 10);
            emailLink.LinkClicked += delegate(object sender, LinkLabelLinkClickedEventArgs e)
            {
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = "mailto:your-email@example.com";
                    psi.UseShellExecute = true;
                    Process.Start(psi);
                }
                catch { }
            };
            p.Controls.Add(emailLink);

            Label wechatCaption = new Label();
            wechatCaption.Text = "微信";
            wechatCaption.AutoSize = true;
            wechatCaption.ForeColor = Color.FromArgb(105, 114, 126);
            wechatCaption.Margin = new Padding(0, 0, 0, 0);
            p.Controls.Add(wechatCaption);

            Label copyHint = new Label();
            copyHint.AutoSize = false;
            copyHint.Size = new Size(210, 18);
            copyHint.Text = "点击微信号可复制";
            copyHint.ForeColor = Color.FromArgb(145, 153, 164);
            copyHint.Font = new Font(this.Font.FontFamily, 8F, FontStyle.Regular);
            copyHint.Margin = new Padding(0, 2, 0, 8);

            LinkLabel wechatLink = new LinkLabel();
            wechatLink.Text = "YourWeChatID";
            wechatLink.AutoSize = true;
            wechatLink.Font = new Font(this.Font.FontFamily, 12F, FontStyle.Bold);
            wechatLink.LinkColor = Color.FromArgb(0, 112, 204);
            wechatLink.ActiveLinkColor = Color.FromArgb(0, 80, 160);
            wechatLink.Margin = new Padding(0, 2, 0, 2);
            wechatLink.LinkClicked += delegate(object sender, LinkLabelLinkClickedEventArgs e)
            {
                try
                {
                    Clipboard.SetText("YourWeChatID");
                    copyHint.Text = "微信号 YourWeChatID 已复制";
                }
                catch { }
            };
            p.Controls.Add(wechatLink);
            p.Controls.Add(copyHint);

            _qrImage = LoadContactQr();
            if (_qrImage != null)
            {
                PictureBox qr = new PictureBox();
                qr.Size = new Size(200, 200);
                qr.SizeMode = PictureBoxSizeMode.Zoom;
                qr.BorderStyle = BorderStyle.FixedSingle;
                qr.BackColor = Color.White;
                qr.Image = _qrImage;
                qr.Margin = new Padding(0, 6, 0, 4);
                p.Controls.Add(qr);

                Label qrCaption = new Label();
                qrCaption.Text = "微信扫码添加";
                qrCaption.AutoSize = true;
                qrCaption.ForeColor = Color.FromArgb(105, 114, 126);
                qrCaption.Margin = new Padding(0, 0, 0, 0);
                p.Controls.Add(qrCaption);
            }
            else
            {
                Label qrMissing = new Label();
                qrMissing.Text = "二维码资源未加载，请直接添加以上微信。";
                qrMissing.AutoSize = false;
                qrMissing.Size = new Size(210, 44);
                qrMissing.ForeColor = Color.FromArgb(170, 80, 30);
                qrMissing.Margin = new Padding(0, 10, 0, 0);
                p.Controls.Add(qrMissing);
            }
            return p;
        }

        private static Image LoadContactQr()
        {
            try
            {
                using (Stream s = ResourceUtil.Open("LabelTool.ContactQr.png", ".ContactQr.png"))
                {
                    if (s == null) return null;
                    using (Image img = Image.FromStream(s))
                    {
                        return new Bitmap(img);
                    }
                }
            }
            catch { return null; }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            base.OnFormClosed(e);
            if (_qrImage != null)
            {
                try { _qrImage.Dispose(); } catch { }
                _qrImage = null;
            }
        }

        private static string HelpFilePath()
        {
            string name = Localization.IsEnglish ? "使用说明.en.txt" : "使用说明.txt";
            return Path.Combine(AppPaths.BaseDir, name);
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            try
            {
                string path = HelpFilePath();
                if (File.Exists(path))
                {
                    string content = File.ReadAllText(path, Encoding.UTF8);
                    content = content.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "\r\n");
                    txtHelp.Text = content;
                    txtHelp.Select(0, 0);
                }
                else
                {
                    txtHelp.Text = Localization.T("help.missing");
                }
            }
            catch (Exception ex)
            {
                txtHelp.Text = Localization.T("help.read_error") + ex.Message;
            }
        }

        private void btnOpen_Click(object sender, EventArgs e)
        {
            try
            {
                string path = HelpFilePath();
                if (!File.Exists(path))
                {
                    Localization.ShowMessageBox(this, Localization.T("help.file_not_found"), Localization.T("help.title"), MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = path;
                psi.UseShellExecute = true;
                Process.Start(psi);
            }
            catch (Exception ex)
            {
                Localization.ShowMessageBox(this, "无法打开使用说明文件：\r\n" + ex.Message, "帮助说明", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
